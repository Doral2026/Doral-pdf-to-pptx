#!/usr/bin/env python3
"""
PDF转PPTX GitHub 发布版打包
============================
产出: dist/PDF转PPTX-GitHub/  → 压缩为 PDF转PPTX-GitHub.zip（约 15MB）
  ├── PDF转PPTX.app            双击 → bootstrap.sh（首次自动装运行时/依赖/模型）
  ├── PDF转PPTX.command        终端备用入口（同上）
  ├── PDF转PPTX-桌面版.command  tkinter 桌面版（需先完成首次初始化）
  └── app/                     代码 + bootstrap + requirements.lock + IOPaint 源码

模型不打包：MinerU 版面模型首次使用时从 ModelScope 自动下载；
           LaMa 权重由 bootstrap 尝试下载（失败不影响 cv 引擎）。

用法: python3 build_github_release.py
"""

# Copyright (c) 2026 Doral · Apache-2.0 · github.com/Doral2026/Doral-pdf-to-pptx
__author__ = "Doral"

import shutil
import subprocess
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent
APP_SRC = PROJECT_ROOT / "pdf2pptx"
DIST_DIR = PROJECT_ROOT / "dist"
OUT_DIR = DIST_DIR / "PDF转PPTX-GitHub"
ZIP_PATH = DIST_DIR / "PDF转PPTX-GitHub.zip"

sys.path.insert(0, str(PROJECT_ROOT))
from build_portable import INFO_PLIST, make_icon  # noqa: E402

APP_FILES = [
    "gui.py", "pipeline_cv.py", "annotation_ui.py", "lama_loader.py",
    "server.py", "ui.html", "bootstrap.py", "bootstrap.sh", "requirements.lock",
]

# .app / .command 启动器：交给 bootstrap.sh（阶段0 下载运行时 → 启动 server）
APP_LAUNCHER_SH = """#!/bin/bash
# PDF转PPTX.app 启动器（GitHub 版）
APP_DIR="$(cd "$(dirname "$0")/../.." && pwd)"
if [ ! -f "$APP_DIR/app/bootstrap.sh" ]; then
  osascript -e 'display dialog "安装包不完整（缺 app/bootstrap.sh）。\\n请完整解压后再使用。" with title "PDF转PPTX" buttons {"好"} default button 1 with icon caution'
  exit 1
fi
exec /bin/bash "$APP_DIR/app/bootstrap.sh"
"""

CMD_LAUNCHER_SH = """#!/bin/bash
# PDF转PPTX GitHub 版启动器（终端）
DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
exec /bin/bash "$DIR/app/bootstrap.sh"
"""

DESKTOP_LAUNCHER_SH = """#!/bin/bash
# PDF转PPTX 桌面版（tkinter，需先完成首次初始化）
DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
RUNTIME_PY="$HOME/Library/Application Support/PDF转PPTX/runtime/bin/python3"
if [ ! -x "$RUNTIME_PY" ]; then
  osascript -e 'display dialog "尚未完成首次初始化。\\n请先双击 PDF转PPTX.command，等待初始化完成后再使用桌面版。" with title "PDF转PPTX" buttons {"好"} default button 1 with icon caution'
  exit 1
fi
export PDF2PPTX_APP_DIR="$DIR/app"
exec "$RUNTIME_PY" "$DIR/app/gui.py"
"""

README_GH = """PDF → PPTX 转换器（GitHub 轻量版）
==============================

一、首次使用（约需 10~40 分钟，一次性）
  1. 完整解压本文件夹，保持结构完整。
  2. 双击「PDF转PPTX.app」，会自动打开浏览器并进入初始化界面：
     · 下载 Python 运行时（60MB）
     · 安装转换依赖（约 1.4GB，国内自动走清华镜像）
     · 从 ModelScope 下载版面模型（约 2.4GB，支持断点续传）
  3. 进度条走完显示「初始化完成」后界面自动刷新，即可正常使用。
  4. 若 macOS 提示"无法验证开发者"，请在 .app 上右键 → 打开 → 打开；
     或执行：xattr -cr <本文件夹拖进来>

二、基本用法
  1. 把 PDF 拖到界面下方输入条（支持多选，排队顺序转换）
  2. 右栏按需调整参数（DPI / 语言 / 擦除引擎 / 水印）
  3. 点「开始转换」，中栏实时显示四个阶段进度
  4. 完成后在右栏「产物」处点「下载 PPTX」
  5. 随时「停止」；左侧「历史」保留所有记录（存于本机）

三、选项说明
  · DPI：150 日常够用；扫描件/小字可用 200-250（更慢）
  · 语言：中文选 ch，英文选 en
  · 引擎：cv = OpenCV（快，推荐先用）；lama = 深度学习（复杂背景更自然，慢）
  · 擦除右下角水印：转换时顺手抹掉右下角固定水印区域

四、桌面版（备用）
  初始化完成后，可双击「PDF转PPTX-桌面版.command」使用窗口版界面，
  功能相同，另支持「标注模式」（OCR 补齐漏识别区域）。

五、常见问题
  · 初始化卡住/失败：查看引导页日志；依赖走清华镜像，模型走 ModelScope，
    均支持断点续传，点「重试初始化」即可。
  · 浏览器没自动打开：手动访问终端里显示的 http://127.0.0.1:xxxx/
  · 转换失败：展开失败步骤查看错误日志，多为 PDF 加密或损坏
  · LaMa 引擎提示缺权重：初始化时 LaMa 权重下载失败，重跑一次初始化即可
  · 所有数据只在本地处理，不经过任何服务器

版本 3.5 · GitHub 轻量分发版
"""


def sh(cmd, **kw):
    print(f"  $ {cmd if isinstance(cmd, str) else ' '.join(cmd)}")
    subprocess.run(cmd, check=True, shell=isinstance(cmd, str), **kw)


def main():
    if OUT_DIR.exists():
        print(f"清理旧构建: {OUT_DIR}")
        shutil.rmtree(OUT_DIR)
    OUT_DIR.mkdir(parents=True)
    app_dir = OUT_DIR / "app"
    app_dir.mkdir(parents=True)

    # ── 1. 代码 ──
    print("━ 复制程序代码")
    for f in APP_FILES:
        shutil.copy2(APP_SRC / f, app_dir / f)
        print(f"  + {f}")
    shutil.copytree(PROJECT_ROOT / "IOPaint-main", app_dir / "IOPaint-main",
                    ignore=shutil.ignore_patterns("__pycache__", "*.pyc", ".git"))
    print("  + IOPaint-main/")

    # ── 2. 启动器 ──
    print("━ 生成启动器")
    cmd_path = OUT_DIR / "PDF转PPTX.command"
    cmd_path.write_text(CMD_LAUNCHER_SH, encoding="utf-8")
    cmd_path.chmod(0o755)

    desk_path = OUT_DIR / "PDF转PPTX-桌面版.command"
    desk_path.write_text(DESKTOP_LAUNCHER_SH, encoding="utf-8")
    desk_path.chmod(0o755)

    app_bundle = OUT_DIR / "PDF转PPTX.app"
    macos_dir = app_bundle / "Contents" / "MacOS"
    res_dir = app_bundle / "Contents" / "Resources"
    macos_dir.mkdir(parents=True)
    res_dir.mkdir(parents=True)
    (app_bundle / "Contents" / "Info.plist").write_text(INFO_PLIST, encoding="utf-8")
    launcher = macos_dir / "launcher"
    launcher.write_text(APP_LAUNCHER_SH, encoding="utf-8")
    launcher.chmod(0o755)
    make_icon(res_dir / "AppIcon.icns")
    print("  + PDF转PPTX.app（含图标）")

    # ── 3. 说明 ──
    (OUT_DIR / "使用说明.txt").write_text(README_GH, encoding="utf-8")

    # ── 4. 清理与压缩 ──
    print("━ 清理与压缩")
    for cache in OUT_DIR.rglob("__pycache__"):
        shutil.rmtree(cache, ignore_errors=True)
    for junk in OUT_DIR.rglob(".DS_Store"):
        junk.unlink(missing_ok=True)

    if ZIP_PATH.exists():
        ZIP_PATH.unlink()
    sh(f'cd "{DIST_DIR}" && zip -r -q -y "PDF转PPTX-GitHub.zip" "PDF转PPTX-GitHub"')

    size_mb = ZIP_PATH.stat().st_size / 1e6
    print(f"\n✅ 构建完成: {ZIP_PATH}  ({size_mb:.1f} MB)")
    print("发布到 GitHub Releases 时作为单文件附件上传即可（远小于 2GB 限制）")


if __name__ == "__main__":
    main()
