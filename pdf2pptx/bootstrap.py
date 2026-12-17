#!/usr/bin/env python3
"""
GitHub 版初始化引导（阶段 1/2）
================================
由 server.py 以子进程方式调用（runtime Python），负责：
  · 阶段1: pip 安装锁定版本依赖（国内自动走清华镜像，失败回退官方源）
  · 阶段2: 从 ModelScope 下载 MinerU 版面模型；尝试下载 LaMa 权重（可选）

输出协议（供 server SSE 转发）:
  PROGRESS|阶段|current|total
  普通日志行

状态文件: DATA_DIR/bootstrap_state.json  {"ready": bool, "lama_ok": bool, ...}
"""

# Copyright (c) 2026 Doral · Apache-2.0 · github.com/Doral2026/Doral-pdf-to-pptx
__author__ = "Doral"

import json
import os
import subprocess
import sys
import threading
import time
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parent
APP_DATA = Path.home() / "Library" / "Application Support" / "PDF转PPTX"
STATE_FILE = APP_DATA / "bootstrap_state.json"
REQUIREMENTS = PROJECT_DIR / "requirements.lock"

MINERU_MODEL_ID = "OpenDataLab/PDF-Extract-Kit-1___0"
MINERU_EXPECT_GB = 2.4          # 用于粗略进度
MIRRORS = [
    None,                        # 先默认（官方/用户已配好的源）
    "https://pypi.tuna.tsinghua.edu.cn/simple",
]


def _progress(stage: str, current: int, total: int):
    print(f"PROGRESS|{stage}|{current}|{total}", flush=True)


def log(msg: str):
    print(msg, flush=True)


def write_state(**kw):
    APP_DATA.mkdir(parents=True, exist_ok=True)
    state = {}
    if STATE_FILE.exists():
        try:
            state = json.loads(STATE_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    state.update(kw)
    STATE_FILE.write_text(json.dumps(state, ensure_ascii=False, indent=1), encoding="utf-8")


def pip_installed_ok() -> bool:
    """快速探测依赖是否已装齐（用 torch/mineru 两个代表包判断）。"""
    r = subprocess.run(
        [sys.executable, "-c", "import torch, cv2, mineru, fastapi"],
        capture_output=True,
    )
    return r.returncode == 0


def stage_deps():
    total_steps = 2
    _progress("依赖安装", 0, total_steps)
    if pip_installed_ok():
        log("[Deps] 依赖已就绪，跳过安装")
        _progress("依赖安装", total_steps, total_steps)
        return

    last_err = None
    for i, mirror in enumerate(MIRRORS):
        cmd = [sys.executable, "-m", "pip", "install",
               "--disable-pip-version-check", "--no-input",
               "-r", str(REQUIREMENTS)]
        if mirror:
            cmd += ["-i", mirror]
        src = mirror or "默认源"
        log(f"[Deps] 安装锁定依赖（{src}，约 1.4GB）…")
        proc = subprocess.Popen(cmd, stdout=subprocess.PIPE,
                                stderr=subprocess.STDOUT, text=True, bufsize=1)
        assert proc.stdout
        for line in proc.stdout:
            line = line.rstrip()
            if not line:
                continue
            if any(k in line for k in ("ERROR", "error:", "Successfully installed",
                                       "Installing collected", "Using cached --")):
                log("  " + line[:200])
        proc.wait()
        if proc.returncode == 0 and pip_installed_ok():
            log(f"[Deps] ✅ 依赖安装完成（{src}）")
            _progress("依赖安装", total_steps, total_steps)
            return
        last_err = f"pip 安装失败（{src}，exit={proc.returncode}）"
        log(f"[Deps] ⚠️ {last_err}，尝试备用源…")

    raise RuntimeError(f"依赖安装失败: {last_err}")


def _modelscope_cache_dir() -> Path:
    return (Path.home() / ".cache" / "modelscope" / "hub" / "models"
            / MINERU_MODEL_ID)


def _model_cache_files() -> list[Path]:
    target = _modelscope_cache_dir()
    if not target.exists():
        return []
    return [f for f in target.rglob("*")
            if f.is_file() and f.suffix in (".safetensors", ".pt", ".onnx", ".bin")]


def stage_models():
    _progress("模型下载", 0, 100)

    # ── MinerU 版面模型（必需）──
    if _model_cache_files():
        log("[Models] MinerU 模型已存在于缓存，跳过下载")
    else:
        log(f"[Models] 从 ModelScope 下载版面模型（约 {MINERU_EXPECT_GB:.1f} GB，支持断点续传）…")
        result = {}

        def _dl():
            try:
                from modelscope import snapshot_download
                snapshot_download(MINERU_MODEL_ID)
                result["ok"] = True
            except Exception as e:
                result["err"] = str(e)

        base = sum(f.stat().st_size for f in _model_cache_files())
        expect = max(MINERU_EXPECT_GB * 1e9 - base, 1e9)
        t = threading.Thread(target=_dl, daemon=True)
        t.start()
        while t.is_alive():
            done = max(0, sum(f.stat().st_size for f in _model_cache_files()) - base)
            _progress("模型下载", min(99, int(done / expect * 99)), 100)
            time.sleep(2)
        t.join()
        if not result.get("ok"):
            raise RuntimeError(f"模型下载失败（检查网络）: {result.get('err')}")
    log("[Models] ✅ MinerU 模型就绪")

    # ── LaMa 权重（可选，lama 引擎用；IOPaint 官方托管在 GitHub Releases）──
    lama_dest = APP_DATA / "models" / "big-lama.pt"
    lama_ok = lama_dest.exists() and lama_dest.stat().st_size > 100_000_000
    if lama_ok:
        log("[Models] LaMa 权重已就绪")
        write_state(lama_ok=True)
        _progress("模型下载", 100, 100)
        return

    log("[Models] 下载 LaMa 权重（196MB，失败不影响 cv 引擎）…")
    lama_urls = [
        "https://github.com/Sanster/models/releases/download/add_big_lama/big-lama.pt",
        "https://ghproxy.cc/https://github.com/Sanster/models/releases/download/add_big_lama/big-lama.pt",
    ]
    lama_dest.parent.mkdir(parents=True, exist_ok=True)
    import urllib.request
    for url in lama_urls:
        try:
            tmp = lama_dest.with_suffix(".part")
            urllib.request.urlretrieve(url, tmp)
            tmp.rename(lama_dest)
            lama_ok = True
            log("[Models] ✅ LaMa 权重就绪")
            break
        except Exception as e:
            log(f"[Models] ⚠️ 下载失败: {str(e)[:120]}")
    if not lama_ok:
        lama_dest.with_suffix(".part").unlink(missing_ok=True)
    write_state(lama_ok=lama_ok)
    _progress("模型下载", 100, 100)


def main():
    APP_DATA.mkdir(parents=True, exist_ok=True)
    write_state(ready=False, started_at=time.time())
    log("── PDF转PPTX 环境初始化 ──")
    try:
        stage_deps()
        stage_models()
        write_state(ready=True, error=None, finished_at=time.time())
        log("✅ 初始化完成！")
    except Exception as e:
        write_state(ready=False, error=str(e), finished_at=time.time())
        log(f"❌ 初始化失败: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
