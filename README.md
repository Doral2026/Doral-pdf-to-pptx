# PDF 转 PPTX · PDF to PPTX Converter

中文 | [English](./README.en.md)

**AI 幻灯片的最后一公里**：NotebookLM 等 AI 工具生成的幻灯片设计感很强、自带配图，但没法输出可编辑的 pptx——导出来的 PDF 一页一张图片，文字全是"画"在图上的。本工具就是把这种**不可编辑的、一张一张图片的 PDF** 转换为**真·可编辑的 pptx 文件**：文字全部可编辑，版式与配图原样保留。一句话定位：**AI 负责好看，本工具负责可编辑。**

做法：AI 版面识别（MinerU）读出每一个文字块的位置和内容 → 擦除原图上的文字（OpenCV Telea / LaMa）→ 在原位置写回真实文本框。全程本地离线处理，数据不出本机。

**English**: **The last mile for AI slides** — decks from NotebookLM-style AI tools look great but export only as image-style PDFs with the text baked in. This tool turns those non-editable, image-based PDFs into **truly editable PPTX**: AI layout recognition (MinerU) → erase the original text (OpenCV Telea / LaMa) → write real text boxes back in place. 100% local & offline; your documents never leave the machine.

🔗 **支持的幻灯片来源**：NotebookLM、Gamma、Genspark、Manus、Kimi 等**任何能导出 PDF 幻灯片的 AI 工具**——只要导出的页面是"图片式"PDF，本工具都能把它还原为可编辑 pptx。

<p align="center">
  <img src="docs/screenshot/web-ui.png" alt="Web 界面 / Web UI" width="720">
</p>

![License](https://img.shields.io/badge/license-Apache--2.0-green)
![Python](https://img.shields.io/badge/python-3.12+-blue)
![Platform](https://img.shields.io/badge/platform-macOS%20Apple%20Silicon-black)
![Release](https://img.shields.io/github/v/release/Doral2026/Doral-pdf-to-pptx)

## 它解决什么问题 / Why

**中文**：NotebookLM 生成的幻灯片很漂亮——版式讲究、配图到位，可它没法输出可编辑的 pptx：导出的 PDF 每一页都是一张图片，文字全"画"在图上。想改个标题、润一句措辞、做本地化翻译，都无从下手。传统"PDF 转 PPT"工具也帮不上忙：要么把整页图片原样贴进每一页（依然不可编辑），要么硬 OCR 一通、版式全乱。本工具换了个思路：逐块识别每个文字块的位置与内容 → 把原图上的文字擦干净 → 再把真实文本框精确写回原位置——得到**文字全部可编辑、版式与配图原样保留**的 pptx。

**English**: NotebookLM slides look great — considered layout, tasteful visuals. But the tool can't output an editable PPTX: the exported PDF is page after page of flattened images, with every character painted onto the picture. Changing a title, rewording a sentence, or localizing the deck is a dead end. Traditional "PDF to PPT" converters don't help either: they paste each page image onto a slide (still uneditable) or run brute-force OCR that wrecks the layout. This tool takes another route: recognize the position and content of every text block → erase the original text from the page image → write real text boxes back at the exact original positions — a PPTX with **fully editable text and untouched layout & visuals**.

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

1. **NotebookLM 工作流**：在 NotebookLM 生成幻灯片 → 导出 PDF → 拖入本工具 → 得到可编辑 pptx，回到 PowerPoint / Keynote / WPS 继续改标题、润措辞、做本地化。
2. **批量转换**：拖入多个 PDF 排队顺序转换，中栏实时显示四个阶段（版面分析 → 渲染 → 擦除 → 组装），随时可停止。
3. **复杂背景选 LaMa 引擎**：纯色/渐变背景用 OpenCV（秒级）；照片、复杂插画的页面切 LaMa 深度学习擦除，痕迹更自然。
4. **漏字修补（桌面版）**：初始化完成后运行 `PDF转PPTX-桌面版.command`，用「标注模式」框选漏识别区域，OCR 补齐后重新生成。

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

## 关于作者

**多乐Doral** — 专注为办公人群与企业老板打造顺手的 AI 智能体工作台、RAG 知识库、业务台账与实用 Agent Skills。

- GitHub：[https://github.com/Doral2026](https://github.com/Doral2026)
- 微信：`DORAL2026`

---

<!-- Crafted by Doral (多乐) · github.com/Doral2026 · 搬运请保留本署名与 LICENSE / Keep this attribution and the LICENSE when mirroring. -->
<p align="right"><sub>Crafted with ♥ by <a href="https://github.com/Doral2026">Doral</a></sub></p>
