#!/bin/bash
# PDF转PPTX GitHub 版 · 阶段0 引导
# 负责：下载免安装 Python 运行时（断点续传）→ 装最小 Web 依赖 → 启动 server
# 之后的依赖/模型安装由 server 驱动 bootstrap.py 完成（Web 界面可见进度）
# Author: Doral (github.com/Doral2026/Doral-pdf-to-pptx)

set -u
DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
DATA_DIR="$HOME/Library/Application Support/PDF转PPTX"
RUNTIME_DIR="$DATA_DIR/runtime"
RUNTIME_PY="$RUNTIME_DIR/bin/python3"
TARBALL="$DATA_DIR/python312.tar.gz"

RUNTIME_URLS=(
  "https://github.com/astral-sh/python-build-standalone/releases/download/20261215/cpython-3.12.16%2B20261215-aarch64-apple-darwin-install_only.tar.gz"
  "https://ghproxy.cc/https://github.com/astral-sh/python-build-standalone/releases/download/20261215/cpython-3.12.16%2B20261215-aarch64-apple-darwin-install_only.tar.gz"
)

mkdir -p "$DATA_DIR"

# ── 1. Python 运行时 ──
if [ ! -x "$RUNTIME_PY" ]; then
  echo "[Bootstrap] 首次使用，下载 Python 运行时（约 60MB）…"
  ok=0
  for url in "${RUNTIME_URLS[@]}"; do
    if curl -fL -C - --retry 3 --connect-timeout 15 -o "$TARBALL" "$url"; then ok=1; break; fi
    echo "[Bootstrap] 源失败，换备用源重试…"
  done
  if [ "$ok" != "1" ] || [ ! -s "$TARBALL" ]; then
    osascript -e 'display dialog "Python 运行时下载失败。\n请检查网络后重试。" with title "PDF转PPTX" buttons {"好"} default button 1 with icon caution' 2>/dev/null
    exit 1
  fi
  echo "[Bootstrap] 解压运行时…"
  tar xzf "$TARBALL" -C "$DATA_DIR" || { echo "解压失败"; exit 1; }
  mv "$DATA_DIR/python" "$RUNTIME_DIR"
  rm -f "$TARBALL"
fi

# ── 2. 最小 Web 依赖（秒级，之后 server 会装完整依赖） ──
if ! "$RUNTIME_PY" -c "import fastapi, uvicorn, multipart" 2>/dev/null; then
  echo "[Bootstrap] 安装 Web 服务依赖…"
  "$RUNTIME_PY" -m pip install --disable-pip-version-check --no-input -q \
    fastapi uvicorn python-multipart \
    || "$RUNTIME_PY" -m pip install --disable-pip-version-check --no-input -q \
       -i https://pypi.tuna.tsinghua.edu.cn/simple fastapi uvicorn python-multipart
fi

# ── 3. 启动 server（--bootstrap-launch：自动触发初始化） ──
export PDF2PPTX_APP_DIR="$DIR"
exec "$RUNTIME_PY" "$DIR/server.py" --open --bootstrap-launch
