# PDF 转 PPTX · PDF to PPTX Converter

中文 | [English](./README.en.md)

把 PDF 重建为**可编辑**的 PPTX：AI 版面识别 → 擦除原文字 → 写回真实文本框。全程本地离线处理，数据不出本机。

**English**: Rebuild PDFs into **editable** PPTX files — AI layout analysis → erase original text → restore real text boxes. 100% local & offline; your documents never leave the machine.

<p align="center">
  <img src="docs/screenshot/web-ui.png" alt="Web 界面 / Web UI" width="720">
</p>

![License](https://img.shields.io/badge/license-Apache--2.0-green)
![Python](https://img.shields.io/badge/python-3.12+-blue)
![Platform](https://img.shields.io/badge/platform-macOS%20Apple%20Silicon-black)
![Release](https://img.shields.io/github/v/release/Doral2026/Doral-pdf-to-pptx)

## 它解决什么问题 / Why

**中文**：从 PDF（尤其 Keynote / 设计工具导出的单页 PDF）复制出来的内容粘贴到 PPT 里是散落的文本碎片。本工具用 MinerU 做版面分析与 OCR，渲染整页图像后擦除文字区域，再把识别出的文字以独立文本框精确写回原位——得到结构完整、可继续编辑的幻灯片。

**English**: Copy-pasting from PDFs (especially single-page exports from Keynote/design tools) into PowerPoint yields scattered text fragments. This tool uses MinerU for layout analysis + OCR, renders each page as an image, erases the text regions, and writes recognized text back as precisely positioned editable text boxes.

## 快速开始 / Quick Start

**方式一：GitHub Release（推荐，macOS Apple Silicon）**

```bash
# 1. 从 Releases 下载 PDF转PPTX-GitHub.zip（约 7MB）并解压
# 2. 双击 PDF转PPTX.app
#    首次使用会自动完成初始化（约 10-40 分钟，一次性）：
#    下载 Python 运行时 → 安装锁定版本依赖 → 从 ModelScope 拉取模型
# 3. 浏览器自动打开操作界面，拖入 PDF 即可
```

**方式二：从源码运行（已有 Python 3.12 环境）**

```bash
git clone https://github.com/Doral2026/Doral-pdf-to-pptx.git
cd Doral-pdf-to-pptx/pdf2pptx
pip install -r requirements.lock          # 全 pin 版本，含 MinerU 3.2.0
export MINERU_MODEL_SOURCE=modelscope     # 模型自动下载
python server.py --open                   # Web 界面（127.0.0.1）
```

**命令行单文件转换：**

```bash
python pipeline_cv.py input.pdf output.pptx --engine cv --dpi 150
```

## 使用示例 / Usage Examples

1. **批量转换**：拖入多个 PDF 排队顺序转换，中栏实时显示四个阶段（版面分析 → 渲染 → 擦除 → 组装），随时可停止。
2. **复杂背景选 LaMa 引擎**：纯色/渐变背景用 OpenCV（秒级）；照片、复杂插画的页面切 LaMa 深度学习擦除，痕迹更自然。
3. **漏字修补（桌面版）**：初始化完成后运行 `PDF转PPTX-桌面版.command`，用「标注模式」框选漏识别区域，OCR 补齐后重新生成。

## 参数说明 / Options

| 参数 / Option | 默认 / Default | 说明 / Description |
|---|---|---|
| DPI | 150 | 渲染精度，扫描件/小字建议 200-250 / Render resolution; 200-250 for scans |
| 语言 / Language | ch | `ch` 中文 / `en` 英文 OCR |
| 引擎 / Engine | cv | `cv`=OpenCV Telea（快）/ `lama`=深度学习（慢，更自然） |
| 水印擦除 / Watermark erase | 开 / On | 擦除右下角固定水印区域 / erase bottom-right watermark |
| 擦除底图 / Erased base PDF | 自动 | 每次转换同时产出无文字底图 PDF，可用于重排 |

## 工作原理 / How It Works

```
PDF ─▶ MinerU 版面分析(布局+OCR) ─▶ pypdfium2 整页渲染
    ─▶ OpenCV Telea / LaMa 擦除文字区域 ─▶ python-pptx 写回可编辑文本框
```

四个阶段逐页展示进度（SSE 实时推送），失败步骤自动展开错误日志；任务历史持久化在 `~/Library/Application Support/PDF转PPTX/`。

## 构建分发包 / Building Distributables

```bash
python3 build_github_release.py    # 7MB 轻量包（首启自举，适合 GitHub Release）
python3 build_portable.py          # 全量便携包（内置运行时+模型，约 4GB，网盘直发）
```

## 致谢 / Acknowledgments

- [MinerU](https://github.com/opendatalab/MinerU) — 版面分析与 OCR
- [IOPaint](https://github.com/Sanster/IOPaint)（内置于 `IOPaint-main/`，Apache-2.0）— LaMa 擦除引擎
- [python-build-standalone](https://github.com/astral-sh/python-build-standalone) — 免安装 Python 运行时

## 许可证 / License

[Apache-2.0](LICENSE) · 内置的 IOPaint 源码保留其原 Apache-2.0 许可 / The vendored IOPaint source retains its original Apache-2.0 license.

<!-- Crafted by Doral (多乐) · github.com/Doral2026 · 搬运请保留本署名与 LICENSE / Keep this attribution and the LICENSE when mirroring. -->
<p align="right"><sub>Crafted with ♥ by <a href="https://github.com/Doral2026">Doral</a></sub></p>
