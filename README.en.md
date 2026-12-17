# PDF to PPTX Converter

English | [中文](./README.md)

Rebuild PDFs into **editable** PowerPoint files: AI layout analysis → erase original text → restore real, precisely positioned text boxes. Everything runs locally and offline — your documents never leave your machine.

<p align="center">
  <img src="docs/screenshot/web-ui.png" alt="Web UI" width="720">
</p>

## Why

Copy-pasting from PDFs (especially single-page exports from Keynote or design tools) produces scattered text fragments. This tool parses the layout with MinerU, renders each page as an image, inpaints the text regions, and writes the recognized text back as editable text boxes — giving you clean, structured, editable slides.

## Quick Start

**Option 1 — GitHub Release (macOS Apple Silicon)**

Download `PDF转PPTX-GitHub.zip` (~7 MB) from Releases, unzip, and double-click `PDF转PPTX.app`. First launch runs a one-time setup (10–40 min): downloads a self-contained Python runtime, installs pinned dependencies, and fetches models from ModelScope. The web UI then opens in your browser automatically.

**Option 2 — From source (Python 3.12)**

```bash
git clone https://github.com/Doral2026/Doral-pdf-to-pptx.git
cd Doral-pdf-to-pptx/pdf2pptx
pip install -r requirements.lock
export MINERU_MODEL_SOURCE=modelscope
python server.py --open          # web UI on 127.0.0.1
```

**Single-file CLI conversion:**

```bash
python pipeline_cv.py input.pdf output.pptx --engine cv --dpi 150
```

## Options

| Option | Default | Description |
|---|---|---|
| DPI | 150 | Render resolution; use 200–250 for scans or small text |
| Language | `ch` | OCR language: `ch` (Chinese) / `en` (English) |
| Engine | `cv` | `cv` = OpenCV Telea (fast) / `lama` = deep-learning inpainting (slow, cleaner) |
| Watermark erase | On | Erase the fixed bottom-right watermark region |

## How It Works

```
PDF ─▶ MinerU layout analysis (layout + OCR) ─▶ full-page rendering (pypdfium2)
    ─▶ text-region inpainting (OpenCV Telea / LaMa) ─▶ editable PPTX (python-pptx)
```

Progress for all four stages streams live over SSE; failures expand with error logs. Job history persists under `~/Library/Application Support/PDF转PPTX/`.

## License

[Apache-2.0](LICENSE). The vendored IOPaint source (`IOPaint-main/`) retains its original Apache-2.0 license.

<!-- Crafted by Doral (多乐) · github.com/Doral2026 · 搬运请保留本署名与 LICENSE / Keep this attribution and the LICENSE when mirroring. -->
<p align="right"><sub>Crafted with ♥ by <a href="https://github.com/Doral2026">Doral</a></sub></p>
