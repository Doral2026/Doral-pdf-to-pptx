#!/usr/bin/env python3
"""
PDF → PPTX 重建 Pipeline（多进程加速版）
=========================================

与 pipeline.py 相同的流程，但 Stage 4 (LaMa 擦除) 使用多进程并行加速。

流程:
 1. MinerU 提取版面 + OCR → middle.json
 2. pypdfium2 渲染每页为图像
 3. LaMa 擦除文字区域（多进程并行）
 4. python-pptx 组装可编辑 PPTX

用法:
 python3 pipeline_mp.py input.pdf output.pptx
 python3 pipeline_mp.py input.pdf output.pptx --workers 4
 python3 pipeline_mp.py input.pdf output.pptx --tmp-dir /tmp/mywork
"""

# Copyright (c) 2026 Doral · Apache-2.0 · github.com/Doral2026/Doral-pdf-to-pptx
__author__ = "Doral"

import argparse
import json
import multiprocessing as mp
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import Optional

import numpy as np
import pypdfium2 as pdfium
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt, Emu

# ─── 项目路径 ───
_PROJECT_DIR = Path(__file__).resolve().parent
_IOPAINT_ROOT = "/Volumes/macwork/pdf转ppt/IOPaint-main"
_MINERU_PYTHON = "/Library/Frameworks/Python.framework/Versions/3.12/bin/python3"
_MINERU_BIN = "/Library/Frameworks/Python.framework/Versions/3.12/bin/mineru"

# 文本类 block — 需要放回 PPT 作为可编辑文本框
TEXT_BLOCK_TYPES = {
    "text", "title", "list", "index", "abstract", "ref_text",
    "doc_title", "paragraph_title", "caption",
    "image_caption", "table_caption", "chart_caption",
    "code_caption", "header", "footer",
    "page_number", "page_footnote", "footnote",
    "interline_equation",
}

# 非文本 block — 在图片上保留（不擦除），不放文本框
NON_TEXT_BLOCK_TYPES = {
    "image", "image_body",
    "table", "table_body",
    "chart", "chart_body",
    "code", "code_body",
    "discarded", "formula_number",
}


# ═════════════════════════════════════════════════════════════
# Stage 1: MinerU 提取版面 + OCR
# ═════════════════════════════════════════════════════════════

def run_mineru(pdf_path: Path, output_dir: Path, lang: str = "ch") -> Path:
    """运行 MinerU CLI，返回 middle.json 路径。"""
    output_dir.mkdir(parents=True, exist_ok=True)

    env = os.environ.copy()
    env["MINERU_MODEL_SOURCE"] = "local"
    env["MINERU_TOOLS_CONFIG_JSON"] = "/Volumes/macwork/macwork/mineru.json"

    cmd = [
        _MINERU_BIN,
        "-p", str(pdf_path),
        "-o", str(output_dir),
        "-b", "pipeline",
        "-l", lang,
        "-f", "true",
        "-t", "true",
    ]

    print(f"[MinerU] 运行: {' '.join(cmd)}")
    result = subprocess.run(cmd, env=env, capture_output=True, text=True, timeout=600)

    if result.returncode != 0:
        print(f"[MinerU] STDERR:\n{result.stderr}")
        raise RuntimeError(f"MinerU 失败 (exit={result.returncode})")

    print(f"[MinerU] STDOUT:\n{result.stdout[-2000:]}")

    pdf_stem = pdf_path.stem
    candidates = list(output_dir.rglob(f"{pdf_stem}_middle.json"))
    if candidates:
        middle_json = candidates[0]
    else:
        raise FileNotFoundError(f"找不到 {pdf_stem}_middle.json")

    print(f"[MinerU] middle.json → {middle_json}")
    return middle_json


# ═════════════════════════════════════════════════════════════
# Stage 2: 渲染 PDF 页面为图像
# ═════════════════════════════════════════════════════════════

def render_pages(pdf_path: Path, dpi: int = 150) -> list[Image.Image]:
    """用 pypdfium2 将 PDF 每页渲染为 PIL Image（RGB）。"""
    print(f"[Render] 渲染 PDF (DPI={dpi})...")
    pdf = pdfium.PdfDocument(str(pdf_path))
    n_pages = len(pdf)

    scale = dpi / 72.0
    images = []

    for i in range(n_pages):
        page = pdf[i]
        bitmap = page.render(scale=scale)
        pil_image = bitmap.to_pil()
        images.append(pil_image.convert("RGB"))
        print(f"  第 {i+1}/{n_pages} 页: {pil_image.size}")

    pdf.close()
    return images


# ═════════════════════════════════════════════════════════════
# Stage 3: 解析 middle.json → 提取文字位置
# ═════════════════════════════════════════════════════════════

def _estimate_font_size_from_block(block: dict) -> int:
    """从 block 内部的 line 级 bbox 高度估算字号（pt）。"""
    lines = block.get("lines", [])
    heights = []
    for line in lines:
        lbbox = line.get("bbox", [])
        if lbbox and len(lbbox) >= 4:
            h = lbbox[3] - lbbox[1]
            if h > 0:
                heights.append(h)

    if not heights:
        bbox = block.get("bbox", [0, 0, 0, 0])
        h_pt = bbox[3] - bbox[1]
    elif len(heights) == 1:
        h_pt = heights[0]
    else:
        import statistics
        h_pt = statistics.median(heights)

    factor = 0.73 if block.get("type", "") in ("title", "doc_title", "paragraph_title") else 0.69
    font_size = int(h_pt * factor)
    return max(6, min(200, font_size))


def parse_layout(middle_json_path: Path) -> list[dict]:
    """解析 middle.json，返回每页的版面数据列表。"""
    with open(middle_json_path, "r", encoding="utf-8") as f:
        middle = json.load(f)

    pdf_info = middle.get("pdf_info", [])
    pages = []

    for page_data in pdf_info:
        page_idx = page_data.get("page_idx", 0)
        page_w, page_h = page_data.get("page_size", [0, 0])
        blocks = page_data.get("preproc_blocks", [])

        text_blocks = []
        for block in blocks:
            block_type = block.get("type", "")
            if block_type in NON_TEXT_BLOCK_TYPES:
                continue

            bbox = block.get("bbox", [0, 0, 0, 0])
            lines = block.get("lines", [])

            all_texts = []
            parsed_lines = []
            for line in lines:
                line_bbox = line.get("bbox", bbox)
                spans = line.get("spans", [])
                line_text = ""
                parsed_spans = []
                for span in spans:
                    span_type = span.get("type", "")
                    span_text = span.get("content", "")
                    span_bbox = span.get("bbox", line_bbox)
                    line_text += span_text
                    parsed_spans.append({
                        "text": span_text,
                        "bbox": span_bbox,
                        "type": span_type,
                    })
                if line_text.strip():
                    all_texts.append(line_text)
                    parsed_lines.append({
                        "bbox": line_bbox,
                        "spans": parsed_spans,
                    })

            if all_texts:
                full_text = "".join(all_texts)
                block_data = {
                    "type": block_type,
                    "bbox": bbox,
                    "text": full_text,
                    "lines": parsed_lines,
                }
                block_data["font_size"] = _estimate_font_size_from_block(block_data)
                text_blocks.append(block_data)

        pages.append({
            "page_idx": page_idx,
            "page_size": [page_w, page_h],
            "text_blocks": text_blocks,
        })

    print(f"[Parse] 共 {len(pages)} 页，文字块: {sum(len(p['text_blocks']) for p in pages)}")
    return pages


# ═════════════════════════════════════════════════════════════
# Stage 4: LaMa 文字擦除（多进程并行）
# ═════════════════════════════════════════════════════════════

def _bbox_to_image_coords(bbox, pdf_size, image_size, padding=2):
    """将 PDF point 坐标转换为图像像素坐标。"""
    pdf_w, pdf_h = pdf_size
    img_w, img_h = image_size
    scale_x = img_w / pdf_w
    scale_y = img_h / pdf_h

    x0 = max(0, int(bbox[0] * scale_x) - padding)
    y0 = max(0, int(bbox[1] * scale_y) - padding)
    x1 = min(img_w, int(bbox[2] * scale_x) + padding)
    y1 = min(img_h, int(bbox[3] * scale_y) + padding)
    return x0, y0, x1, y1


def _estimate_font_color(pil_img: Image.Image, bbox, pdf_size, image_size) -> tuple:
    """从图像中采样文字区域的主色。"""
    x0, y0, x1, y1 = _bbox_to_image_coords(bbox, pdf_size, image_size, padding=0)
    x0 = max(0, x0)
    y0 = max(0, y0)
    x1 = min(pil_img.width, x1)
    y1 = min(pil_img.height, y1)

    if x1 <= x0 or y1 <= y0:
        return (0, 0, 0)

    crop = np.array(pil_img.crop((x0, y0, x1, y1)))
    if crop.size == 0:
        return (0, 0, 0)

    h, w = crop.shape[:2]
    edge_w = max(1, w // 7)
    edge_h = max(1, h // 7)
    edges = []
    if h > edge_h * 2:
        edges.append(crop[:edge_h, :])
        edges.append(crop[-edge_h:, :])
    if w > edge_w * 2:
        edges.append(crop[:, :edge_w])
        edges.append(crop[:, -edge_w:])
    if edges:
        edge_pixels = np.concatenate([e.reshape(-1, 3) for e in edges], axis=0)
        bg_color = np.mean(edge_pixels, axis=0).astype(int)
    else:
        bg_color = np.mean(crop.reshape(-1, 3), axis=0).astype(int)

    all_pixels = crop.reshape(-1, 3).astype(float)
    dist = np.sqrt(np.sum((all_pixels - bg_color.astype(float)) ** 2, axis=1))
    threshold = np.percentile(dist, 90)
    text_mask = dist >= threshold
    if text_mask.any():
        text_pixels = all_pixels[text_mask]
        mean_color = np.mean(text_pixels, axis=0).astype(int)
        return (int(mean_color[0]), int(mean_color[1]), int(mean_color[2]))
    return (int(bg_color[0]), int(bg_color[1]), int(bg_color[2]))


def _mp_init():
    """多进程 worker 初始化：忽略 SIGINT，设置项目路径。"""
    import signal
    signal.signal(signal.SIGINT, signal.SIG_IGN)

    # 确保 worker 能找到 lama_loader
    if str(_PROJECT_DIR) not in sys.path:
        sys.path.insert(0, str(_PROJECT_DIR))


def _erase_one_page(args_tuple):
    """多进程 worker：擦除单页文字区域。

    args_tuple: (page_index, img_path, pdf_size, text_blocks, skip_blocks)
    返回: (page_index, output_path)
    """
    page_index, img_path, pdf_size, text_blocks, skip_blocks = args_tuple

    from lama_loader import LaMaInpainter
    eraser = LaMaInpainter(device="cpu")

    pil_img = Image.open(img_path)
    img_np = np.array(pil_img)
    img_size = pil_img.size  # (w, h)

    erase_bboxes = []
    for block in text_blocks:
        if block["type"] in skip_blocks:
            continue
        x0, y0, x1, y1 = _bbox_to_image_coords(block["bbox"], pdf_size, img_size)
        if x1 > x0 and y1 > y0:
            erase_bboxes.append([x0, y0, x1, y1])

    # 水印 bbox（固定右下角，每页都擦除）
    pdf_w, pdf_h = pdf_size
    watermark_bbox_pdf = [pdf_w * 0.91, pdf_h * 0.965, pdf_w * 0.998, pdf_h * 0.998]
    wx0, wy0, wx1, wy1 = _bbox_to_image_coords(watermark_bbox_pdf, pdf_size, img_size)
    erase_bboxes.append([wx0, wy0, wx1, wy1])

    if erase_bboxes:
        cleaned = eraser.erase_from_bboxes(img_np, erase_bboxes)
        cleaned_rgb = cleaned[..., ::-1] if cleaned.shape[-1] == 3 else cleaned
        result_img = Image.fromarray(cleaned_rgb)
    else:
        result_img = pil_img.copy()

    # 写入临时文件传回主进程
    fd, tmp_path = tempfile.mkstemp(suffix=".png", dir=os.path.dirname(img_path))
    os.close(fd)
    result_img.save(tmp_path)
    return (page_index, tmp_path)


def erase_text_regions(
    page_images: list[Image.Image],
    layout_pages: list[dict],
    skip_blocks: set = None,
    n_workers: int = None,
    progress_callback=None,
) -> list[Image.Image]:
    """用 LaMa 擦除每页的文字区域（多进程并行）。

    Args:
        page_images: 原始页面图像列表
        layout_pages: 版面数据列表
        skip_blocks: 不擦除的 block 类型集合
        n_workers: 并行进程数（默认 min(cpu_count, 页数, 8)）
        progress_callback: 进度回调 (completed, total)
    """
    if skip_blocks is None:
        skip_blocks = {
            "image", "image_body", "table", "table_body",
            "chart", "chart_body", "code", "code_body",
        }

    n_workers = n_workers or min((mp.cpu_count() or 4), len(page_images), 8)
    print(f"[LaMa] 并行擦除（{n_workers} workers）...")

    # 先把图片写入临时目录，供 worker 进程读取
    tmp_dir = tempfile.mkdtemp(prefix="pdf2pptx_erase_")
    try:
        img_paths = []
        for i, pil_img in enumerate(page_images):
            p = os.path.join(tmp_dir, f"page_{i:04d}.png")
            pil_img.save(p)
            img_paths.append(p)

        # 在主进程估计颜色（需要直接修改 layout_pages 中的 block dict）
        for i, page_data in enumerate(layout_pages):
            pil_img = page_images[i]
            pdf_size = page_data["page_size"]
            img_size = (pil_img.width, pil_img.height)
            for block in page_data["text_blocks"]:
                if "color_rgb" not in block:
                    block["color_rgb"] = _estimate_font_color(
                        pil_img, block["bbox"], pdf_size, img_size)

        # 准备 worker 任务
        tasks = []
        for i, page_data in enumerate(layout_pages):
            pdf_size = page_data["page_size"]
            tasks.append((i, img_paths[i], pdf_size,
                          page_data["text_blocks"], skip_blocks))

        # 并行执行
        results = {}
        completed = 0
        t0 = time.time()

        with mp.Pool(processes=n_workers, initializer=_mp_init) as pool:
            for idx, out_path in pool.imap_unordered(_erase_one_page, tasks):
                results[idx] = out_path
                completed += 1
                elapsed = time.time() - t0
                avg_t = elapsed / completed
                eta = avg_t * (len(tasks) - completed)
                print(f"  第 {idx+1} 页: 擦除完成 ({completed}/{len(tasks)}, "
                      f"avg={avg_t:.1f}s/页, ETA={eta:.0f}s)")
                if progress_callback:
                    progress_callback(completed, len(tasks))

        # 按页序加载结果
        clean_images = []
        for i in range(len(page_images)):
            if i in results:
                clean_images.append(Image.open(results[i]).copy())
                os.unlink(results[i])
            else:
                clean_images.append(page_images[i].copy())

        total_t = time.time() - t0
        print(f"[LaMa] 完成 {len(page_images)} 页，总耗时 {total_t:.1f}s，"
              f"平均 {total_t/len(page_images):.1f}s/页")
        return clean_images

    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


# ═════════════════════════════════════════════════════════════
# Stage 5: 组装 PPTX
# ═════════════════════════════════════════════════════════════

def _pt_to_inches(pt: float) -> float:
    """PostScript point → inches."""
    return pt / 72.0


def assemble_pptx(
    clean_images: list[Image.Image],
    layout_pages: list[dict],
    output_path: Path,
    default_font_name: str = "Microsoft YaHei",
    default_font_size: int = 14,
):
    """构建可编辑 PPTX。"""
    print(f"[PPTX] 组装 {len(clean_images)} 页...")

    prs = Presentation()
    bg_tmp_dir = Path(tempfile.mkdtemp(prefix="pdf2pptx_bg_"))
    color_report = []

    try:
        for i, (pil_img, page_data) in enumerate(zip(clean_images, layout_pages)):
            pdf_w, pdf_h = page_data["page_size"]

            slide_w_inches = _pt_to_inches(pdf_w)
            slide_h_inches = _pt_to_inches(pdf_h)
            prs.slide_width = Inches(slide_w_inches)
            prs.slide_height = Inches(slide_h_inches)

            slide_layout = prs.slide_layouts[6]  # blank
            slide = prs.slides.add_slide(slide_layout)

            # ── 背景图片 ──
            bg_path = bg_tmp_dir / f"bg_{i}.png"
            pil_img.save(str(bg_path))
            slide.shapes.add_picture(
                str(bg_path),
                Inches(0), Inches(0),
                Inches(slide_w_inches), Inches(slide_h_inches),
            )

            # ── 文字文本框 ──
            text_blocks = sorted(
                page_data["text_blocks"],
                key=lambda b: (b["bbox"][1], b["bbox"][0])
            )

            for block in text_blocks:
                bbox = block["bbox"]
                text = block["text"]
                if not text.strip():
                    continue

                left = Inches(_pt_to_inches(bbox[0]))
                top = Inches(_pt_to_inches(bbox[1]))
                width = Inches(max(0.1, _pt_to_inches(bbox[2] - bbox[0] + 40)))
                height = Inches(max(0.1, _pt_to_inches(bbox[3] - bbox[1])))

                txBox = slide.shapes.add_textbox(left, top, width, height)
                tf = txBox.text_frame
                tf.word_wrap = True
                tf.margin_left = Emu(0)
                tf.margin_right = Emu(0)

                font_size = block.get("font_size", default_font_size)
                color = tuple(block.get("color_rgb", (0, 0, 0)))

                p = tf.paragraphs[0]
                p.text = text

                for run in p.runs:
                    run.font.name = default_font_name
                    run.font.size = Pt(font_size)
                    run.font.color.rgb = RGBColor(*color)

                if block["type"] in ("title", "doc_title", "paragraph_title"):
                    p.alignment = PP_ALIGN.CENTER
                else:
                    p.alignment = PP_ALIGN.LEFT

                if block["type"] in ("title", "doc_title", "paragraph_title"):
                    for run in p.runs:
                        run.font.bold = True

                hex_color = "#{:02X}{:02X}{:02X}".format(*color)
                text_preview = text[:30] + "…" if len(text) > 30 else text
                print(f"    [{block['type']}] 颜色={color} {hex_color}  "
                      f"字号≈{font_size}pt  \"{text_preview}\"")
                color_report.append({
                    "page": i + 1,
                    "type": block["type"],
                    "text": text,
                    "font_size_pt": font_size,
                    "color_rgb": list(color),
                    "color_hex": hex_color,
                    "bbox_pdf": block["bbox"],
                })

            print(f"  第 {i+1} 页: {len(text_blocks)} 个文本框")

        prs.save(str(output_path))
    finally:
        shutil.rmtree(bg_tmp_dir, ignore_errors=True)

    # ── 保存颜色报告 ──
    color_json_path = output_path.with_suffix(".colors.json")
    with open(color_json_path, "w", encoding="utf-8") as f:
        json.dump({"pages": len(clean_images), "text_colors": color_report}, f,
                  ensure_ascii=False, indent=2)
    print(f"[PPTX] 保存到 {output_path}")
    print(f"[颜色] 报告 → {color_json_path}")


# ═════════════════════════════════════════════════════════════
# 主流程
# ═════════════════════════════════════════════════════════════

def run(pdf_path: Path, output_pptx: Path,
         tmp_dir: Optional[Path] = None,
         resume: bool = False, dpi: int = 150,
         workers: int = None):
    """完整 Pipeline（多进程加速版）。

    Args:
        pdf_path: 输入 PDF
        output_pptx: 输出 PPTX
        tmp_dir: 临时目录
        resume: 是否复用已有 MinerU 输出
        dpi: 渲染 DPI
        workers: LaMa 并行进程数（默认自动选择）
    """
    if tmp_dir is None:
        tmp_dir = Path("/tmp/pdf2pptx_work")
    tmp_dir.mkdir(parents=True, exist_ok=True)

    mineru_out = tmp_dir / "mineru_output"

    if resume:
        candidates = list(mineru_out.rglob(f"{pdf_path.stem}_middle.json"))
        if not candidates:
            raise FileNotFoundError(f"无法恢复: 缺少 middle.json")
        middle_json_path = candidates[0]
        print(f"[Resume] 使用已有 middle.json → {middle_json_path}")
    else:
        middle_json_path = run_mineru(pdf_path, mineru_out)

    page_images = render_pages(pdf_path, dpi=dpi)
    layout_pages = parse_layout(middle_json_path)

    if len(layout_pages) != len(page_images):
        print(f"[警告] 版面页数({len(layout_pages)}) ≠ 渲染页数({len(page_images)})")
        n = min(len(layout_pages), len(page_images))
        layout_pages = layout_pages[:n]
        page_images = page_images[:n]

    clean_images = erase_text_regions(page_images, layout_pages, n_workers=workers)
    assemble_pptx(clean_images, layout_pages, output_pptx)

    print(f"\n✅ 完成！输出: {output_pptx}")
    return output_pptx


def main():
    parser = argparse.ArgumentParser(
        description="PDF → 可编辑 PPTX 重建 Pipeline（多进程加速版）",
    )
    parser.add_argument("pdf", type=Path, help="输入 PDF 路径")
    parser.add_argument("output", type=Path, help="输出 PPTX 路径")
    parser.add_argument("--tmp-dir", type=Path, help="临时工作目录")
    parser.add_argument("--lang", default="ch", help="OCR 语言 (ch/en)")
    parser.add_argument("--dpi", type=int, default=150,
                        help="渲染 DPI (默认150, 越大越清晰但LaMa越慢)")
    parser.add_argument("--resume", action="store_true",
                        help="复用已有 MinerU 输出，跳过版面分析")
    parser.add_argument("--workers", type=int, default=None,
                        help="LaMa 并行进程数（默认自动: min(cpu_count, 页数, 8)）")
    args = parser.parse_args()

    if not args.pdf.exists():
        print(f"❌ 文件不存在: {args.pdf}")
        sys.exit(1)

    run(args.pdf, args.output.resolve(), args.tmp_dir,
         resume=args.resume, dpi=args.dpi, workers=args.workers)


if __name__ == "__main__":
    main()
