#!/usr/bin/env python3
"""
PDF转PPTX Web 服务（localhost 单机版）
======================================
FastAPI 后端：
  · 服务 Web UI（同目录 ui.html）
  · POST /api/jobs                上传 PDF 并创建转换任务（排队顺序执行）
  · GET  /api/jobs                历史任务列表
  · GET  /api/jobs/{id}           任务详情
  · GET  /api/jobs/{id}/events    SSE 实时日志 + 进度
  · POST /api/jobs/{id}/stop      停止任务（终止进程组）
  · GET  /api/jobs/{id}/files/{kind}  下载产物（pptx / pdf）
  · GET  /api/health              环境自检

数据目录: ~/Library/Application Support/PDF转PPTX/
用法: python3 server.py [--port 8765]
"""

# Copyright (c) 2026 Doral · Apache-2.0 · github.com/Doral2026/Doral-pdf-to-pptx
__author__ = "Doral"

import argparse
import asyncio
import json
import os
import signal
import socket
import sys
import threading
import time
import uuid
import webbrowser
from pathlib import Path
from typing import Optional

import uvicorn
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse

APP_DIR = Path(__file__).resolve().parent
BUNDLE_ROOT = Path(os.environ.get("PDF2PPTX_BUNDLE_ROOT", "") or APP_DIR.parent)
PIPELINE_SCRIPT = APP_DIR / "pipeline_cv.py"
UI_FILE = APP_DIR / "ui.html"

DATA_DIR = Path.home() / "Library" / "Application Support" / "PDF转PPTX"
JOBS_DIR = DATA_DIR / "jobs"
STATE_FILE = DATA_DIR / "jobs.json"
BOOTSTRAP_STATE_FILE = DATA_DIR / "bootstrap_state.json"
MAX_UPLOAD = 1024 * 1024 * 1024  # 1GB

# bundle 版：带 mineru.json 的全量便携包；github 版：轻量包，首次需初始化
MODE = "bundle" if (BUNDLE_ROOT / "mineru.json").exists() else "github"

TERMINAL_STATES = {"done", "failed", "stopped"}
MAX_LOG_LINES = 800

app = FastAPI(title="PDF转PPTX", docs_url=None, redoc_url=None)


# ─── 初始化引导（仅 github 版） ───

class BootstrapRunner:
    """驱动 bootstrap.py 子进程，聚合状态供 UI 轮询。"""

    def __init__(self):
        self.running = False
        self.stage = ""
        self.current = 0
        self.total = 0
        self.log_tail: list[str] = []
        self.proc: Optional[asyncio.subprocess.Process] = None

    def is_ready(self) -> bool:
        if BOOTSTRAP_STATE_FILE.exists():
            try:
                return bool(json.loads(BOOTSTRAP_STATE_FILE.read_text(encoding="utf-8")).get("ready"))
            except Exception:
                return False
        return False

    def state(self) -> dict:
        rec = {}
        if BOOTSTRAP_STATE_FILE.exists():
            try:
                rec = json.loads(BOOTSTRAP_STATE_FILE.read_text(encoding="utf-8"))
            except Exception:
                pass
        return {
            "mode": MODE,
            "running": self.running,
            "stage": self.stage,
            "current": self.current,
            "total": self.total,
            "log_tail": self.log_tail[-40:],
            "ready": bool(rec.get("ready")),
            "error": rec.get("error"),
            "lama_ok": bool(rec.get("lama_ok")),
        }

    async def run(self):
        if self.running:
            return
        self.running = True
        self.stage, self.current, self.total = "", 0, 0
        try:
            self.proc = await asyncio.create_subprocess_exec(
                sys.executable, str(APP_DIR / "bootstrap.py"),
                stdout=asyncio.subprocess.PIPE, stderr=asyncio.subprocess.STDOUT,
                cwd=str(APP_DIR), env={**os.environ, "PYTHONUNBUFFERED": "1"},
            )
            assert self.proc.stdout
            async for raw in self.proc.stdout:
                line = raw.decode("utf-8", errors="replace").rstrip()
                if not line:
                    continue
                if line.startswith("PROGRESS|"):
                    parts = line.split("|")
                    if len(parts) >= 4:
                        try:
                            self.stage = parts[1]
                            self.current = int(parts[2])
                            self.total = int(parts[3])
                        except ValueError:
                            pass
                    continue
                self.log_tail.append(line)
                if len(self.log_tail) > 200:
                    self.log_tail.pop(0)
            await self.proc.wait()
        except Exception as e:
            self.log_tail.append(f"[Bootstrap] 启动失败: {e}")
        finally:
            self.running = False
            self.proc = None

    async def auto_start(self):
        if MODE == "github" and not self.is_ready():
            await self.run()


boot = BootstrapRunner()


# ─── 任务存储 ───

class Job:
    def __init__(self, job_id: str, filename: str, params: dict):
        self.id = job_id
        self.filename = filename
        self.params = params
        self.status = "queued"
        self.created_at = time.time()
        self.started_at: Optional[float] = None
        self.finished_at: Optional[float] = None
        self.error: Optional[str] = None
        self.progress: dict = {"stage": "", "current": 0, "total": 0}
        self.outputs: dict = {}
        self.dir = JOBS_DIR / job_id
        self.log_lines: list[str] = []
        self.subscribers: list[asyncio.Queue] = []
        self.proc: Optional[asyncio.subprocess.Process] = None

    def to_dict(self) -> dict:
        return {
            "id": self.id,
            "filename": self.filename,
            "params": self.params,
            "status": self.status,
            "created_at": self.created_at,
            "started_at": self.started_at,
            "finished_at": self.finished_at,
            "error": self.error,
            "progress": self.progress,
            "outputs": self.outputs,
        }

    async def broadcast(self, event: dict):
        for q in list(self.subscribers):
            await q.put(event)

    def add_log(self, line: str):
        self.log_lines.append(line)
        if len(self.log_lines) > MAX_LOG_LINES:
            self.log_lines.pop(0)


class JobStore:
    def __init__(self):
        self.jobs: dict[str, Job] = {}
        self.queue: asyncio.Queue = asyncio.Queue()
        self._worker_task: Optional[asyncio.Task] = None

    def load_state(self):
        JOBS_DIR.mkdir(parents=True, exist_ok=True)
        if STATE_FILE.exists():
            try:
                for rec in json.loads(STATE_FILE.read_text(encoding="utf-8")):
                    job = Job(rec["id"], rec["filename"], rec.get("params", {}))
                    job.status = rec["status"] if rec["status"] in TERMINAL_STATES else "failed"
                    job.created_at = rec.get("created_at", 0)
                    job.started_at = rec.get("started_at")
                    job.finished_at = rec.get("finished_at")
                    job.error = rec.get("error")
                    job.outputs = rec.get("outputs", {})
                    if job.status not in TERMINAL_STATES:
                        job.status = "failed"
                        job.error = job.error or "服务重启导致任务中断"
                        job.finished_at = time.time()
                    # 从日志文件恢复最近日志
                    log_file = JOBS_DIR / job.id / "pipeline.log"
                    if log_file.exists():
                        lines = log_file.read_text(encoding="utf-8", errors="replace").splitlines()
                        job.log_lines = lines[-MAX_LOG_LINES:]
                    self.jobs[job.id] = job
            except Exception as e:
                print(f"[Store] 恢复历史任务失败: {e}", file=sys.stderr)

    def persist(self):
        try:
            recs = [j.to_dict() for j in sorted(self.jobs.values(), key=lambda j: -j.created_at)]
            STATE_FILE.write_text(json.dumps(recs, ensure_ascii=False, indent=1), encoding="utf-8")
        except Exception as e:
            print(f"[Store] 写状态失败: {e}", file=sys.stderr)

    def add(self, job: Job):
        self.jobs[job.id] = job
        self.queue.put_nowait(job)
        self.persist()

    async def worker(self):
        while True:
            job: Job = await self.queue.get()
            try:
                await self._run(job)
            except Exception as e:
                job.status = "failed"
                job.error = str(e)
                job.finished_at = time.time()
                await job.broadcast({"type": "status", "status": job.status, "error": job.error})
                self.persist()

    async def _run(self, job: Job):
        job.status = "running"
        job.started_at = time.time()
        await job.broadcast({"type": "status", "status": "running"})
        self.persist()

        stem = Path(job.filename).stem
        pdf_path = job.dir / "input.pdf"
        out_pptx = job.dir / f"{stem}_output.pptx"
        log_file = job.dir / "pipeline.log"

        env = os.environ.copy()
        env["PDF2PPTX_BUNDLE_ROOT"] = str(BUNDLE_ROOT)
        env["PYTHONUNBUFFERED"] = "1"
        if MODE == "github":
            # 无本地模型，让 MinerU 从 ModelScope 自动下载/读取缓存
            env["PDF2PPTX_MINERU_SOURCE"] = "modelscope"

        p = job.params
        cmd = [
            sys.executable, str(PIPELINE_SCRIPT),
            str(pdf_path), str(out_pptx),
            "--engine", p.get("engine", "cv"),
            "--dpi", str(p.get("dpi", 150)),
            "--lang", p.get("lang", "ch"),
        ]
        if not p.get("watermark", True):
            cmd.append("--no-watermark-erase")

        try:
            proc = await asyncio.create_subprocess_exec(
                *cmd, stdout=asyncio.subprocess.PIPE, stderr=asyncio.subprocess.STDOUT,
                start_new_session=True, cwd=str(APP_DIR), env=env,
            )
        except Exception as e:
            job.status = "failed"
            job.error = f"启动转换引擎失败: {e}"
            job.finished_at = time.time()
            await job.broadcast({"type": "status", "status": "failed", "error": job.error})
            self.persist()
            return

        job.proc = proc
        log_fh = log_file.open("a", encoding="utf-8")
        try:
            async for raw in proc.stdout:
                line = raw.decode("utf-8", errors="replace").rstrip()
                if not line:
                    continue
                log_fh.write(line + "\n")
                log_fh.flush()
                if line.startswith("PROGRESS|"):
                    parts = line.split("|")
                    if len(parts) >= 4:
                        try:
                            job.progress = {"stage": parts[1],
                                            "current": int(parts[2]),
                                            "total": int(parts[3])}
                            await job.broadcast({"type": "progress", **job.progress})
                        except ValueError:
                            pass
                    continue
                job.add_log(line)
                await job.broadcast({"type": "log", "line": line})
            await proc.wait()
        finally:
            log_fh.close()
            job.proc = None

        if job.status == "stopping":
            job.status = "stopped"
            job.error = None
        elif proc.returncode == 0 and out_pptx.exists():
            job.status = "done"
            job.outputs = {}
            for f in job.dir.glob("*.pptx"):
                job.outputs["pptx"] = f.name
            for f in job.dir.glob("*output.pdf"):
                job.outputs["pdf"] = f.name
        else:
            job.status = "failed"
            job.error = f"转换失败 (exit={proc.returncode})，请查看日志"
        job.finished_at = time.time()

        # 发出收尾事件（供停止按钮切换等）
        await job.broadcast({
            "type": "done", "status": job.status,
            "error": job.error, "outputs": job.outputs,
        })
        self.persist()


store = JobStore()


@app.on_event("startup")
async def _startup():
    store.load_state()
    store._worker_task = asyncio.create_task(store.worker())
    if _open_url:
        threading.Timer(0.8, lambda: webbrowser.open(_open_url)).start()
    if _bootstrap_launch:
        asyncio.create_task(boot.auto_start())


# ─── UI 静态页 ───

@app.get("/", include_in_schema=False)
async def index():
    if UI_FILE.exists():
        return FileResponse(UI_FILE, media_type="text/html")
    return JSONResponse({"error": "ui.html 缺失"}, status_code=500)


# ─── API ───

@app.get("/api/health")
async def health():
    # mineru 定位：bundle 版在 runtime/bin；github 版与 server 同解释器目录
    mineru = Path(sys.executable).resolve().parent / "mineru"
    return {
        "version": "3.5",
        "mode": MODE,
        "python": sys.version.split()[0],
        "bundle_root": str(BUNDLE_ROOT),
        "mineru_ok": mineru.exists() or bool(os.environ.get("PDF2PPTX_DEV")),
        "pipeline_ok": PIPELINE_SCRIPT.exists(),
        "bootstrap_ready": boot.is_ready() if MODE == "github" else True,
        "jobs_running": sum(1 for j in store.jobs.values() if j.status == "running"),
    }


@app.get("/api/bootstrap")
async def bootstrap_state():
    return boot.state()


@app.post("/api/bootstrap/run")
async def bootstrap_run():
    if MODE != "github":
        raise HTTPException(409, "bundle 版无需初始化")
    if boot.is_ready():
        return {"ok": True, "already": True}
    if boot.running:
        return {"ok": True, "already": True}
    asyncio.create_task(boot.run())
    return {"ok": True}


@app.post("/api/jobs")
async def create_job(
    file: UploadFile = File(...),
    engine: str = Form("cv"),
    dpi: int = Form(150),
    lang: str = Form("ch"),
    watermark: bool = Form(True),
):
    if not PIPELINE_SCRIPT.exists():
        raise HTTPException(500, "找不到 pipeline_cv.py")
    if MODE == "github" and not boot.is_ready():
        raise HTTPException(409, "环境初始化未完成，请等待初始化结束后再提交")
    if engine not in ("cv", "lama"):
        raise HTTPException(400, "engine 须为 cv 或 lama")
    if lang not in ("ch", "en"):
        raise HTTPException(400, "lang 须为 ch 或 en")
    dpi = max(72, min(400, dpi))
    if not (file.filename or "").lower().endswith(".pdf"):
        raise HTTPException(400, "只支持 PDF 文件")

    job_id = uuid.uuid4().hex[:12]
    job = Job(job_id, file.filename or "未命名.pdf",
              {"engine": engine, "dpi": dpi, "lang": lang, "watermark": watermark})
    job.dir.mkdir(parents=True, exist_ok=True)

    dest = job.dir / "input.pdf"
    size = 0
    try:
        with dest.open("wb") as fh:
            while chunk := await file.read(1024 * 1024):
                size += len(chunk)
                if size > MAX_UPLOAD:
                    raise HTTPException(413, "文件超过 1GB 上限")
                fh.write(chunk)
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(500, f"保存文件失败: {e}")
    if size == 0:
        raise HTTPException(400, "空文件")

    store.add(job)
    return job.to_dict()


@app.get("/api/jobs")
async def list_jobs():
    recs = sorted((j.to_dict() for j in store.jobs.values()),
                  key=lambda j: -j["created_at"])
    return recs


@app.get("/api/jobs/{job_id}")
async def job_detail(job_id: str):
    job = store.jobs.get(job_id)
    if not job:
        raise HTTPException(404, "任务不存在")
    d = job.to_dict()
    d["log_lines"] = job.log_lines
    return d


@app.get("/api/jobs/{job_id}/events")
async def job_events(job_id: str):
    job = store.jobs.get(job_id)
    if not job:
        raise HTTPException(404, "任务不存在")

    async def gen():
        q: asyncio.Queue = asyncio.Queue()
        job.subscribers.append(q)
        try:
            # 先回放缓冲日志与当前进度
            for line in job.log_lines:
                yield f"data: {json.dumps({'type': 'log', 'line': line}, ensure_ascii=False)}\n\n"
            if job.progress.get("stage"):
                yield f"data: {json.dumps({'type': 'progress', **job.progress}, ensure_ascii=False)}\n\n"
            if job.status in TERMINAL_STATES:
                yield f"data: {json.dumps({'type': 'done', 'status': job.status, 'error': job.error, 'outputs': job.outputs}, ensure_ascii=False)}\n\n"
                return
            # 实时事件
            while True:
                try:
                    ev = await asyncio.wait_for(q.get(), timeout=15)
                except asyncio.TimeoutError:
                    yield ": keepalive\n\n"
                    continue
                yield f"data: {json.dumps(ev, ensure_ascii=False)}\n\n"
                if ev.get("type") == "done":
                    return
        finally:
            if q in job.subscribers:
                job.subscribers.remove(q)

    return StreamingResponse(gen(), media_type="text/event-stream",
                             headers={"Cache-Control": "no-cache",
                                      "X-Accel-Buffering": "no"})


@app.post("/api/jobs/{job_id}/stop")
async def stop_job(job_id: str):
    job = store.jobs.get(job_id)
    if not job:
        raise HTTPException(404, "任务不存在")
    if job.status == "queued":
        # 排队中的任务直接标记取消（worker 取到后跳过）
        job.status = "stopped"
        job.finished_at = time.time()
        await job.broadcast({"type": "done", "status": "stopped", "outputs": {}})
        store.persist()
        return {"ok": True}
    if job.status != "running" or job.proc is None:
        raise HTTPException(409, f"任务当前状态 {job.status}，无法停止")

    job.status = "stopping"
    try:
        pgid = os.getpgid(job.proc.pid)
        os.killpg(pgid, signal.SIGTERM)
    except ProcessLookupError:
        pass
    except Exception as e:
        try:
            job.proc.kill()
        except Exception:
            pass
        print(f"[Stop] killpg 失败改用 kill: {e}", file=sys.stderr)
    return {"ok": True}


@app.get("/api/jobs/{job_id}/files/{kind}")
async def download_file(job_id: str, kind: str):
    job = store.jobs.get(job_id)
    if not job:
        raise HTTPException(404, "任务不存在")
    if kind not in ("pptx", "pdf"):
        raise HTTPException(400, "kind 须为 pptx 或 pdf")
    name = job.outputs.get(kind)
    if not name:
        raise HTTPException(404, "该产物尚未生成")
    path = job.dir / name
    if not path.exists():
        raise HTTPException(404, "文件缺失")
    return FileResponse(path, filename=name,
                        media_type="application/octet-stream")


# ─── 入口 ───

def _free_port(start: int) -> int:
    for p in range(start, start + 40):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", p))
                return p
            except OSError:
                continue
    return 0


def main():
    global _open_url, _bootstrap_launch
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=8765,
                    help="起始端口（被占用则自动向后寻找）")
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--open", action="store_true", help="启动后自动打开浏览器")
    ap.add_argument("--bootstrap-launch", action="store_true",
                    help="由 bootstrap.sh 启动：自动执行首次初始化")
    args = ap.parse_args()

    DATA_DIR.mkdir(parents=True, exist_ok=True)
    _bootstrap_launch = args.bootstrap_launch
    port = _free_port(args.port)
    if not port:
        print("未找到可用端口", file=sys.stderr)
        sys.exit(1)
    _open_url = f"http://127.0.0.1:{port}/"
    uvicorn.run(app, host=args.host, port=port, log_level="warning")


_open_url: Optional[str] = None
_bootstrap_launch: bool = False


if __name__ == "__main__":
    main()
