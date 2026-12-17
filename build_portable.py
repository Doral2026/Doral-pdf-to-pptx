#!/usr/bin/env python3
"""
PDF转PPTX 便携版一键打包脚本 (macOS arm64)
==========================================
产出: dist/PDF转PPTX-便携版/  —— 自包含目录，拷走即可用
  ├── PDF转PPTX.app            双击启动
  ├── PDF转PPTX.command        备用启动（终端）
  ├── runtime/                 免安装 Python + 全部依赖
  ├── app/                     程序代码
  ├── models/                  LaMa 权重 + MinerU 版面模型
  ├── mineru.json              模型路径配置（相对路径，可迁移）
  └── 使用说明.txt

用法:
  python3 build_portable.py            # 完整构建
  python3 build_portable.py --skip-pip # 跳过依赖安装（已有 runtime 时增量构建）
"""

# Copyright (c) 2026 Doral · Apache-2.0 · github.com/Doral2026/Doral-pdf-to-pptx
__author__ = "Doral"

import argparse
import shutil
import subprocess
import sys
import urllib.request
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent          # /Volumes/macwork/pdf转ppt
APP_SRC = PROJECT_ROOT / "pdf2pptx"                      # 代码目录
DIST_DIR = PROJECT_ROOT / "dist"
BUNDLE_DIR = DIST_DIR / "PDF转PPTX-便携版"

SYSTEM_PYTHON = "/Library/Frameworks/Python.framework/Versions/3.12/bin/python3"

# python-build-standalone（可迁移的免安装 Python）
PBS_URL = ("https://github.com/astral-sh/python-build-standalone/releases/"
           "download/20261215/cpython-3.12.16%2B20261215-aarch64-apple-darwin-install_only.tar.gz")
PBS_CACHE = Path("/tmp/pdf2pptx_build/python312.tar.gz")

# 需要安装的依赖（版本与当前验证过的开发环境一致）
PIP_PACKAGES = [
    str(PROJECT_ROOT / "MinerU-master"),          # MinerU 本体（本地源码安装）
    "mineru[vlm,pipeline]",                       # 触发 extras（torch/transformers/onnxruntime 等）
    "torch==2.12.0",
    "torchvision==0.27.0",
    "transformers==4.57.6",
    "opencv-python==4.13.0.92",
    "opencv-contrib-python==4.10.0.84",           # 最后安装，cv2 生效版本与开发环境一致
    "img2pdf==0.6.3",
    "tkinterdnd2==0.7.0",                         # 0.7.0 起自带 Tcl/Tk 9 的 tkdnd 二进制
    # MinerU 未声明的传递依赖（运行时验证发现）
    "six",
    "timm",
    "einops",
    "python-bidi",
    "ujson",
    "rapidocr-onnxruntime",
    "scipy",
    "pandas",
    # Web 服务
    "fastapi",
    "uvicorn",
    "python-multipart",
    # 兼容性锁定：新大版本与 MinerU 3.2.0 不兼容（PageChars API 变更）
    "pdftext==0.6.3",
    "pypdfium2==4.30.0",
]

LAUNCHER_SH = """#!/bin/bash
# PDF转PPTX Web 版启动器（首选）
DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
if [ ! -x "$DIR/runtime/bin/python3" ]; then
  osascript -e 'display dialog "未找到 runtime 目录。\\n请从完整安装包整体解压后再使用。" with title "PDF转PPTX" buttons {"好"} default button 1 with icon caution' 
  exit 1
fi
export PDF2PPTX_BUNDLE_ROOT="$DIR"
exec "$DIR/runtime/bin/python3" "$DIR/app/server.py" --open
"""

DESKTOP_LAUNCHER_SH = """#!/bin/bash
# PDF转PPTX 桌面版启动器（tkinter 备用）
DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
if [ ! -x "$DIR/runtime/bin/python3" ]; then
  osascript -e 'display dialog "未找到 runtime 目录。\\n请从完整安装包整体解压后再使用。" with title "PDF转PPTX" buttons {"好"} default button 1 with icon caution' 
  exit 1
fi
export PDF2PPTX_BUNDLE_ROOT="$DIR"
exec "$DIR/runtime/bin/python3" "$DIR/app/gui.py"
"""

APP_LAUNCHER_SH = """#!/bin/bash
# PDF转PPTX.app 启动器（Web 版，bundle 与 runtime 同级存放）
APP_DIR="$(cd "$(dirname "$0")/../.." && pwd)"
BUNDLE_DIR="$(dirname "$APP_DIR")"
if [ ! -x "$BUNDLE_DIR/runtime/bin/python3" ]; then
  osascript -e 'display dialog "未找到 runtime 目录。\\nPDF转PPTX.app 必须与 runtime 文件夹放在同一目录。\\n请从完整安装包整体解压后再使用。" with title "PDF转PPTX" buttons {"好"} default button 1 with icon caution'
  exit 1
fi
export PDF2PPTX_BUNDLE_ROOT="$BUNDLE_DIR"
exec "$BUNDLE_DIR/runtime/bin/python3" "$BUNDLE_DIR/app/server.py" --open
"""

INFO_PLIST = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleName</key><string>PDF转PPTX</string>
    <key>CFBundleDisplayName</key><string>PDF转PPTX</string>
    <key>CFBundleIdentifier</key><string>com.local.pdf2pptx</string>
    <key>CFBundleVersion</key><string>3.5</string>
    <key>CFBundleShortVersionString</key><string>3.5</string>
    <key>CFBundleExecutable</key><string>launcher</string>
    <key>CFBundleIconFile</key><string>AppIcon</string>
    <key>CFBundlePackageType</key><string>APPL</string>
    <key>NSHighResolutionCapable</key><true/>
    <key>LSMinimumSystemVersion</key><string>11.0</string>
</dict>
</plist>
"""

README = """PDF → PPTX 转换器（便携版）
==============================

一、首次使用
  1. 本工具是「绿色便携版」，整个文件夹拷贝到哪里都能用，
     但请保持文件夹结构完整（runtime、app、models 缺一不可）。
  2. 双击「PDF转PPTX.app」即可启动，会自动在浏览器打开操作界面
     （数据全程不出本机，服务只监听 127.0.0.1）。
     如果 macOS 提示"无法验证开发者"，请改用下面任一方法：
     · 在「PDF转PPTX.app」上右键 → 点「打开」→ 再点「打开」（只需一次）
     · 或双击「PDF转PPTX.command」从终端启动
  3. 若系统提示"Apple 无法检查是否包含恶意软件"，可打开终端执行：
     xattr -cr <本文件夹拖进来>
  4. 偏好桌面窗口的话，可改用「PDF转PPTX-桌面版.command」启动
     传统桌面版（功能相同，界面为窗口应用）。

二、基本用法（Web 界面）
  1. 把 PDF 拖到界面下方输入条（支持一次拖入多个，排队顺序转换）
  2. 右栏按需调整参数，点「开始转换」
  3. 中栏实时显示四个阶段：版面分析 → 渲染 → 擦除文字 → 组装 PPTX
  4. 转换完成后在右栏「产物」处点「下载 PPTX」保存
  5. 随时点「停止」中断当前转换；左侧「历史」保留所有记录

三、选项说明
  · DPI：页面渲染精度。150 日常够用；扫描件/小字可用 200-250（更慢）
  · 语言：PDF 里的文字语言（中文选 ch，英文选 en）
  · 引擎：
      cv   = OpenCV 传统算法，速度快，适合纯色/渐变背景的页面（推荐先用这个）
      lama = 深度学习模型，擦字痕迹更自然，适合复杂背景，速度慢很多
  · 擦除右下角水印：转换时顺手抹掉页面右下角的固定水印区域

四、标注模式（进阶，桌面版功能）
  若转换后某些文字没被识别（PPT 里缺失），可用「PDF转PPTX-桌面版.command」
  启动桌面版，点「标注模式」框选漏掉的区域，用 OCR 补齐后重新生成 PPTX。

五、常见问题
  · 提示"未找到 runtime 目录"：请整体解压安装包，不要只拷贝 app
  · 浏览器没自动打开：手动访问启动器终端里显示的 http://127.0.0.1:xxxx/
  · 转换很慢：第一次使用需加载模型，属正常；大批量建议夜间挂机
  · 转换失败：展开失败步骤查看错误日志，多为 PDF 加密或损坏
  · 输出的 PPT 里字体与原稿略有差异：以微软雅黑呈现，可在 PPT 里全选后统一改字体

版本 3.5 · Web 界面便携分发版
"""


def sh(cmd, **kw):
    print(f"  $ {cmd if isinstance(cmd, str) else ' '.join(cmd)}")
    subprocess.run(cmd, check=True, shell=isinstance(cmd, str), **kw)


def step(title):
    print(f"\n━━ {title} " + "━" * max(0, 50 - len(title)))


def ensure_runtime_tarball():
    if PBS_CACHE.exists() and PBS_CACHE.stat().st_size > 10_000_000:
        return PBS_CACHE
    print(f"  下载 python-build-standalone …")
    PBS_CACHE.parent.mkdir(parents=True, exist_ok=True)
    urllib.request.urlretrieve(PBS_URL, PBS_CACHE)
    return PBS_CACHE


def make_icon(dest_icns: Path):
    """用 PIL 绘制应用图标并生成 .icns"""
    iconset = dest_icns.parent / "AppIcon.iconset"
    iconset.mkdir(parents=True, exist_ok=True)

    script = f'''
from PIL import Image, ImageDraw
import math

S = 1024
img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)

# ── 背景：圆角方块 + 垂直渐变（iOS 蓝） ──
margin = 100
r = 224
grad = Image.new("RGBA", (S, S), (0, 0, 0, 0))
gd = ImageDraw.Draw(grad)
top = (10, 132, 255)     # #0A84FF
bot = (0, 64, 180)       # #0040B4
for y in range(S):
    t = y / S
    c = tuple(int(top[i] + (bot[i] - top[i]) * t) for i in range(3)) + (255,)
    gd.line([(0, y), (S, y)], fill=c)
mask = Image.new("L", (S, S), 0)
md = ImageDraw.Draw(mask)
md.rounded_rectangle([margin, margin, S - margin, S - margin], radius=r, fill=255)
img.paste(grad, (0, 0), mask)

# ── 左侧：白色文档 ──
doc_x0, doc_y0 = 260, 250
doc_x1, doc_y1 = 560, 774
d.rounded_rectangle([doc_x0, doc_y0, doc_x1, doc_y1], radius=36, fill=(255, 255, 255, 255))
# 折角
fold = 64
d.polygon([(doc_x1 - fold, doc_y0), (doc_x1, doc_y0 + fold), (doc_x1 - fold, doc_y0 + fold)],
          fill=(210, 225, 245, 255))
# 文字线条
for i, (lw, ly) in enumerate([(220, 380), (220, 450), (160, 520)]):
    d.rounded_rectangle([doc_x0 + 50, ly, doc_x0 + 50 + lw, ly + 26], radius=13,
                        fill=(170, 185, 205, 255))

# ── 右下：幻灯片徽章 ──
sx0, sy0 = 520, 560
sx1, sy1 = 790, 730
d.rounded_rectangle([sx0 - 14, sy0 - 14, sx1 + 14, sy1 + 14], radius=40,
                    fill=(255, 255, 255, 255))
d.rounded_rectangle([sx0, sy0, sx1, sy1], radius=28, fill=(255, 149, 0, 255))
# 幻灯片标题条
d.rounded_rectangle([sx0 + 26, sy0 + 24, sx0 + 150, sy0 + 52], radius=12,
                    fill=(255, 255, 255, 230))
# 幻灯片内容条
for ly in (600, 650):
    d.rounded_rectangle([sx0 + 26, ly, sx1 - 26, ly + 18], radius=9,
                        fill=(255, 255, 255, 180))

# ── 箭头（文档 → 幻灯片） ──
ax0, ay = 585, 420
d.line([(ax0, ay), (ax0 + 110, ay)], fill=(255, 255, 255, 255), width=22)
d.polygon([(ax0 + 150, ay), (ax0 + 105, ay - 34), (ax0 + 105, ay + 34)], fill=(255, 255, 255, 255))

img.save("{iconset}/icon_512x512@2x.png")
for size, name in [(16, "16x16"), (32, "16x16@2x"), (32, "32x32"), (64, "32x32@2x"),
                   (128, "128x128"), (256, "128x128@2x"), (256, "256x256"), (512, "256x256@2x"),
                   (512, "512x512")]:
    img.resize((size, size), Image.LANCZOS).save("{iconset}/icon_" + name + ".png")
print("icon drawn")
'''
    subprocess.run([SYSTEM_PYTHON, "-c", script], check=True)
    sh(f'iconutil -c icns "{iconset}" -o "{dest_icns}"')
    shutil.rmtree(iconset, ignore_errors=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--skip-pip", action="store_true", help="跳过 pip 依赖安装")
    args = ap.parse_args()

    app_dir = BUNDLE_DIR / "app"
    runtime_dir = BUNDLE_DIR / "runtime"
    models_dir = BUNDLE_DIR / "models"
    app_bundle = BUNDLE_DIR / "PDF转PPTX.app"

    DIST_DIR.mkdir(parents=True, exist_ok=True)
    if BUNDLE_DIR.exists():
        print(f"清理旧构建: {BUNDLE_DIR}")
        shutil.rmtree(BUNDLE_DIR)
    BUNDLE_DIR.mkdir(parents=True)

    # ── 1. 代码 ──
    step("复制程序代码")
    app_dir.mkdir()
    for f in ["gui.py", "pipeline_cv.py", "annotation_ui.py", "lama_loader.py",
              "server.py", "ui.html"]:
        shutil.copy2(APP_SRC / f, app_dir / f)
        print(f"  + {f}")
    # IOPaint 源码（LaMa 引擎需要）
    shutil.copytree(PROJECT_ROOT / "IOPaint-main", app_dir / "IOPaint-main",
                    ignore=shutil.ignore_patterns("__pycache__", "*.pyc", ".git"))
    print("  + IOPaint-main/")

    # ── 2. 运行时 ──
    step("部署免安装 Python 运行时")
    tarball = ensure_runtime_tarball()
    runtime_dir.parent.mkdir(parents=True, exist_ok=True)
    sh(f'tar xzf "{tarball}" -C "{BUNDLE_DIR}"')  # 解出 python/
    shutil.move(str(BUNDLE_DIR / "python"), str(runtime_dir))
    sh(f'"{runtime_dir}/bin/python3" --version')

    # ── 3. 依赖 ──
    if not args.skip_pip:
        step("安装 Python 依赖（数 GB，请耐心等待）")
        py = str(runtime_dir / "bin/python3")
        sh([py, "-m", "pip", "install", "--no-input", "--upgrade", "pip"])
        for pkg in PIP_PACKAGES:
            sh([py, "-m", "pip", "install", "--no-input", pkg])
    else:
        print("  (--skip-pip) 跳过")

    # ── 4. 模型 ──
    step("复制模型文件")
    models_dir.mkdir()
    lama_src = APP_SRC / "models" / "big-lama.pt"
    if lama_src.exists():
        print(f"  + big-lama.pt ({lama_src.stat().st_size/1e6:.0f} MB)")
        shutil.copy2(lama_src, models_dir / "big-lama.pt")
    else:
        print("  ⚠️  未找到 big-lama.pt，LaMa 引擎将不可用")

    mineru_models = Path("/Volumes/macwork/macwork/.cache/modelscope/hub/models/OpenDataLab/PDF-Extract-Kit-1___0")
    if mineru_models.exists():
        size_gb = sum(f.stat().st_size for f in mineru_models.rglob("*") if f.is_file()) / 1e9
        print(f"  + PDF-Extract-Kit-1.0 ({size_gb:.1f} GB)")
        shutil.copytree(mineru_models, models_dir / "PDF-Extract-Kit-1.0", symlinks=True)
    else:
        print("  ⚠️  未找到 MinerU 版面模型，转换将不可用！")

    # mineru.json（相对路径 → 换目录也能用）
    (BUNDLE_DIR / "mineru.json").write_text("""{
    "bucket_info": {},
    "latex-delimiter-config": {
        "display": {"left": "$$", "right": "$$"},
        "inline": {"left": "$", "right": "$"}
    },
    "llm-aided-config": {
        "title_aided": {"api_key": "your_api_key", "base_url": "",
            "model": "", "enable_thinking": false, "enable": false}
    },
    "models-dir": {
        "pipeline": "models/PDF-Extract-Kit-1.0",
        "vlm": ""
    },
    "config_version": "1.3.1"
}
""", encoding="utf-8")
    print("  + mineru.json（相对路径，包整体可迁移）")

    # ── 5. 启动器 ──
    step("生成启动器")
    cmd_path = BUNDLE_DIR / "PDF转PPTX.command"
    cmd_path.write_text(LAUNCHER_SH, encoding="utf-8")
    cmd_path.chmod(0o755)
    print("  + PDF转PPTX.command（Web 版）")

    desk_path = BUNDLE_DIR / "PDF转PPTX-桌面版.command"
    desk_path.write_text(DESKTOP_LAUNCHER_SH, encoding="utf-8")
    desk_path.chmod(0o755)
    print("  + PDF转PPTX-桌面版.command（tkinter 备用）")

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

    # ── 6. 使用说明 ──
    (BUNDLE_DIR / "使用说明.txt").write_text(README, encoding="utf-8")
    print("  + 使用说明.txt")

    # ── 7. 清理 ──
    step("清理与收尾")
    for cache in BUNDLE_DIR.rglob("__pycache__"):
        shutil.rmtree(cache, ignore_errors=True)
    # runtime 内的 pip 缓存
    for junk in ["share/doc", "share/man"]:
        p = runtime_dir / junk
        if p.exists():
            shutil.rmtree(p, ignore_errors=True)

    total_gb = sum(f.stat().st_size for f in BUNDLE_DIR.rglob("*") if f.is_file()) / 1e9
    print(f"\n✅ 构建完成: {BUNDLE_DIR}")
    print(f"   总大小: {total_gb:.1f} GB")
    print(f"\n验证方式:")
    print(f'  "{runtime_dir}/bin/python3" "{app_dir}/server.py" --open   # Web 版')
    print(f'  或双击 "{BUNDLE_DIR}/PDF转PPTX.app"')


if __name__ == "__main__":
    main()
