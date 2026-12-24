# PDF to PPTX Converter

English | [中文](./README.md)

**The last mile for AI-generated slides**: AI tools like NotebookLM produce beautifully designed, image-rich slides — but they can't export an editable PPTX. What you get is an image-style PDF, one flattened picture per page, with every character "painted" onto the image. This tool converts such **non-editable, image-based PDFs into truly editable PPTX files**: all text editable, layout and visuals preserved as-is. In one line: **AI makes it beautiful; this tool makes it editable.**

How: AI layout recognition (MinerU) reads the position and content of every text block → the original text is erased from the page image (OpenCV Telea / LaMa) → real text boxes are written back at the exact original positions. Everything runs locally and offline — your documents never leave your machine.

🔗 **Works with AI slide tools**: NotebookLM, Gamma, Genspark, Manus, Kimi — and **any AI tool that can export PDF slides**. As long as the exported pages are image-style PDFs, they can be rebuilt into an editable PPTX.

<p align="center">
  <img src="docs/screenshot/web-ui.png" alt="Web UI" width="720">
</p>

## Why

NotebookLM slides look great — considered layout, tasteful visuals. But the tool can't hand you an editable PPTX: the export is a PDF where every page is a flattened image and the text is baked into the picture. Changing a title, rewording a sentence, or localizing the deck is a dead end. Traditional "PDF to PPT" converters don't help either: they either paste each page image onto a slide (still uneditable) or brute-force OCR it into a broken layout. This tool goes the other way: read the position and content of every text block → erase the original text from the page image → write real text boxes back at the exact original positions — a PPTX with fully editable text and the layout & visuals kept exactly as generated.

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

## Usage Examples

1. **NotebookLM workflow**: generate slides in NotebookLM → export the PDF → drop it into this tool → get an editable PPTX and keep polishing titles, wording, and localization in PowerPoint / Keynote / Google Slides.
2. **Batch conversion**: drop in multiple PDFs and they convert sequentially, with live four-stage progress in the middle column (layout analysis → render → erase → assemble). Stop anytime.
3. **LaMa engine for complex backgrounds**: OpenCV handles solid/gradient backgrounds in seconds; switch pages with photos or complex illustrations to LaMa deep-learning inpainting for cleaner results.
4. **Fix missed text (desktop app)**: after first-run setup, run `PDF转PPTX-桌面版.command`, box missed regions in annotation mode, and regenerate after OCR fills them in.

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

## About the Author

**Doral (`多乐Doral`)** — builds practical AI agent workbenches, RAG knowledge bases, business ledgers and reusable Agent Skills for office teams and business owners.

- GitHub: [https://github.com/Doral2026](https://github.com/Doral2026)
- WeChat: `DORAL2026`

---

<!-- Crafted by Doral (多乐) · github.com/Doral2026 · 搬运请保留本署名与 LICENSE / Keep this attribution and the LICENSE when mirroring. -->
<p align="right"><sub>Crafted with ♥ by <a href="https://github.com/Doral2026">Doral</a></sub></p>
