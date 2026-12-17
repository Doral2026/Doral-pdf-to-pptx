#!/usr/bin/env python3
"""
PDF → PPTX 重建 Pipeline（OpenCV Telea 轻量版）
================================================

与 pipeline.py 相同的流程，但 Stage 4 用 OpenCV Telea 算法替代 LaMa 深度学习模型。
适合背景为纯色/渐变的 Keynote 导出 PDF，速度快 100 倍以上，无需 torch / 196MB 模型。

流程:
 1. MinerU 提取版面 + OCR → middle.json
 2. pypdfium2 渲染每页为图像
 3. OpenCV Telea 擦除文字区域（多进程并行）
 4. python-pptx 组装可编辑 PPTX

用法:
 python3 pipeline_cv.py input.pdf output.pptx
 python3 pipeline_cv.py input.pdf output.pptx --workers 4
 python3 pipeline_cv.py input.pdf output.pptx --inpaint-radius 5

依赖: numpy, pypdfium2, PIL, python-pptx, opencv-python
"""

# Copyright (c) 2026 Doral · Apache-2.0 · github.com/Doral2026/Doral-pdf-to-pptx
__author__ = "Doral"

import argparse
import io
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

import cv2
import numpy as np
import pypdfium2 as pdfium
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt, Emu

# ─── 项目路径（便携包内自动定位，无需硬编码） ───
_PROJECT_DIR = Path(__file__).resolve().parent
_BUNDLE_ROOT = Path(os.environ.get("PDF2PPTX_BUNDLE_ROOT", "") or _PROJECT_DIR.parent)


def _find_iopaint_root() -> Path:
    candidates = [
        _PROJECT_DIR / "iopaint",
        _BUNDLE_ROOT / "app" / "iopaint",
        _PROJECT_DIR / "IOPaint-main",
        _PROJECT_DIR.parent / "IOPaint-main",
    ]
    for c in candidates:
        if (c / "iopaint" / "model" / "lama.py").exists():
            return c
    return candidates[0]


def _find_mineru_bin() -> str:
    """定位 mineru CLI：优先与当前解释器同目录（便携包 runtime），再退回 PATH。"""
    candidates = [
        Path(sys.executable).resolve().parent / "mineru",
        _BUNDLE_ROOT / "runtime" / "bin" / "mineru",
    ]
    for c in candidates:
        if c.exists():
            return str(c)
    which = shutil.which("mineru")
    return which or str(candidates[0])


def _find_mineru_config() -> Optional[str]:
    """定位 mineru.json（模型路径配置），并把相对模型路径改写为绝对路径写入临时副本。

    这样便携包整体移动位置后依然可用（免重写配置）。
    """
    candidates = [
        _BUNDLE_ROOT / "mineru.json",
        _PROJECT_DIR / "mineru.json",
    ]
    src = next((c for c in candidates if c.exists()), None)
    if not src:
        return os.environ.get("MINERU_TOOLS_CONFIG_JSON")

    try:
        cfg = json.loads(src.read_text(encoding="utf-8"))
        models_dir = cfg.get("models-dir", {}).get("pipeline", "")
        if models_dir and not Path(models_dir).is_absolute():
            resolved = _BUNDLE_ROOT / models_dir
            if not resolved.exists():
                resolved = src.parent / models_dir
            cfg["models-dir"]["pipeline"] = str(resolved)
            tmp_cfg = Path(tempfile.gettempdir()) / "pdf2pptx_mineru_config.json"
            tmp_cfg.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
            return str(tmp_cfg)
    except Exception:
        pass
    return str(src)


_IOPAINT_ROOT = str(_find_iopaint_root())
_MINERU_BIN = _find_mineru_bin()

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

# OpenCV Telea 默认参数
DEFAULT_INPAINT_RADIUS = 5  # 像素扩散半径


# ─── 结构化进度输出（GUI 子进程模式解析用） ───
def _progress(stage: str, current: int, total: int):
    print(f"PROGRESS|{stage}|{current}|{total}", flush=True)


# ═════════════════════════════════════════════════════════════
# Stage 1: MinerU 提取版面 + OCR
# ═════════════════════════════════════════════════════════════

def run_mineru(pdf_path: Path, output_dir: Path, lang: str = "ch") -> Path:
    """运行 MinerU CLI，返回 middle.json 路径。"""
    output_dir.mkdir(parents=True, exist_ok=True)

    env = os.environ.copy()
    # 模型来源：默认 local（便携包），GitHub 版由 server 设为 modelscope 自动下载
    env["MINERU_MODEL_SOURCE"] = os.environ.get("PDF2PPTX_MINERU_SOURCE", "local")
    mineru_config = _find_mineru_config()
    if mineru_config:
        env["MINERU_TOOLS_CONFIG_JSON"] = mineru_config

    cmd = [
        _MINERU_BIN,
        "-p", str(pdf_path),
        "-o", str(output_dir),
        "-b", "pipeline",
        "-l", lang,
        "-f", "true",
        "-t", "true",
    ]

    print(f"[MinerU] 运行: {' '.join(cmd)}", flush=True)
    result = subprocess.run(cmd, env=env, capture_output=True, text=True, timeout=1800)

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
# Stage 4: OpenCV Telea 文字擦除（多进程并行）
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


def _build_inpaint_mask(img_shape, erase_bboxes):
    """根据 bbox 列表构建 OpenCV inpaint 用的 mask（单通道 uint8）。

    mask 中白色(255) = 需要修复的区域，黑色(0) = 保留区域。
    """
    h, w = img_shape[:2]
    mask = np.zeros((h, w), dtype=np.uint8)
    for x0, y0, x1, y1 in erase_bboxes:
        x0, y0 = max(0, x0), max(0, y0)
        x1, y1 = min(w, x1), min(h, y1)
        if x1 > x0 and y1 > y0:
            mask[y0:y1, x0:x1] = 255
    return mask


def _mp_init():
    """多进程 worker 初始化：忽略 SIGINT。"""
    import signal
    signal.signal(signal.SIGINT, signal.SIG_IGN)


def _erase_one_page(args_tuple):
    """多进程 worker：用 OpenCV Telea 擦除单页文字区域。

    args_tuple: (page_index, img_path, pdf_size, text_blocks, skip_blocks, inpaint_radius, erase_watermark)
    返回: (page_index, output_path)
    """
    page_index, img_path, pdf_size, text_blocks, skip_blocks, inpaint_radius, erase_watermark = args_tuple

    pil_img = Image.open(img_path)
    img_np = np.array(pil_img)  # RGB
    img_size = pil_img.size  # (w, h)

    erase_bboxes = _collect_erase_bboxes(pil_img, pdf_size, text_blocks, skip_blocks, erase_watermark)

    if erase_bboxes:
        # OpenCV Telea 需要 BGR 输入
        img_bgr = cv2.cvtColor(img_np, cv2.COLOR_RGB2BGR)
        mask = _build_inpaint_mask(img_bgr.shape, erase_bboxes)
        inpainted = cv2.inpaint(img_bgr, mask, inpaint_radius, cv2.INPAINT_TELEA)
        result_np = cv2.cvtColor(inpainted, cv2.COLOR_BGR2RGB)
    else:
        result_np = img_np

    result_img = Image.fromarray(result_np)

    # 写入临时文件传回主进程
    fd, tmp_path = tempfile.mkstemp(suffix=".png", dir=os.path.dirname(img_path))
    os.close(fd)
    result_img.save(tmp_path)
    return (page_index, tmp_path)


def _collect_erase_bboxes(pil_img, pdf_size, text_blocks, skip_blocks, erase_watermark=True):
    """汇总单页需要擦除的 bbox 列表（图像像素坐标）。"""
    img_size = pil_img.size
    erase_bboxes = []
    for block in text_blocks:
        if block["type"] in skip_blocks:
            continue
        x0, y0, x1, y1 = _bbox_to_image_coords(block["bbox"], pdf_size, img_size)
        if x1 > x0 and y1 > y0:
            erase_bboxes.append([x0, y0, x1, y1])

    # 水印 bbox（固定右下角，可选擦除）
    if erase_watermark:
        pdf_w, pdf_h = pdf_size
        watermark_bbox_pdf = [pdf_w * 0.91, pdf_h * 0.965, pdf_w * 0.998, pdf_h * 0.998]
        wx0, wy0, wx1, wy1 = _bbox_to_image_coords(watermark_bbox_pdf, pdf_size, img_size)
        erase_bboxes.append([wx0, wy0, wx1, wy1])
    return erase_bboxes


def erase_text_regions(
    page_images: list[Image.Image],
    layout_pages: list[dict],
    skip_blocks: set = None,
    n_workers: int = None,
    inpaint_radius: int = DEFAULT_INPAINT_RADIUS,
    progress_callback=None,
    engine: str = "cv",
    erase_watermark: bool = True,
) -> list[Image.Image]:
    """擦除每页的文字区域。

    Args:
        engine: "cv" = OpenCV Telea 多进程并行（快）；
                "lama" = LaMa 深度学习模型（质量高，串行执行）
        erase_watermark: 是否同时擦除右下角固定区域的水印
        progress_callback: 进度回调 (completed, total)
    """
    if skip_blocks is None:
        skip_blocks = {
            "image", "image_body", "table", "table_body",
            "chart", "chart_body", "code", "code_body",
        }

    if engine == "lama":
        return _erase_text_regions_lama(
            page_images, layout_pages, skip_blocks,
            inpaint_radius, progress_callback, erase_watermark,
        )

    n_workers = n_workers or min((mp.cpu_count() or 4), len(page_images), 8)
    print(f"[OpenCV Telea] 并行擦除（{n_workers} workers, radius={inpaint_radius}px）...", flush=True)

    # 先把图片写入临时目录，供 worker 进程读取
    tmp_dir = tempfile.mkdtemp(prefix="pdf2pptx_cv_")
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
                          page_data["text_blocks"], skip_blocks, inpaint_radius,
                          erase_watermark))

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
                      f"avg={avg_t:.1f}s/页, ETA={eta:.0f}s)", flush=True)
                _progress("擦除文字", completed, len(tasks))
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
        print(f"[OpenCV Telea] 完成 {len(page_images)} 页，总耗时 {total_t:.1f}s，"
              f"平均 {total_t/len(page_images):.1f}s/页", flush=True)
        return clean_images

    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def _erase_text_regions_lama(
    page_images, layout_pages, skip_blocks,
    inpaint_radius, progress_callback, erase_watermark,
) -> list[Image.Image]:
    """LaMa 深度学习擦除（串行，共享同一个模型实例）。"""
    print("[LaMa] 深度学习擦除模式（CPU 串行）...", flush=True)
    _progress("LaMa 擦除", 0, len(page_images))

    from lama_loader import LaMaInpainter
    eraser = LaMaInpainter(device="cpu")

    t0 = time.time()
    clean_images = []
    for i, page_data in enumerate(layout_pages):
        pil_img = page_images[i]
        pdf_size = page_data["page_size"]
        img_size = (pil_img.width, pil_img.height)

        # 估计颜色（供后续文本框使用）
        for block in page_data["text_blocks"]:
            if "color_rgb" not in block:
                block["color_rgb"] = _estimate_font_color(
                    pil_img, block["bbox"], pdf_size, img_size)

        erase_bboxes = _collect_erase_bboxes(
            pil_img, pdf_size, page_data["text_blocks"], skip_blocks, erase_watermark)

        if erase_bboxes:
            img_np = np.array(pil_img)  # RGB
            mask = _build_inpaint_mask(img_np.shape, erase_bboxes)
            result_np = eraser.erase(img_np, mask)  # BGR 输出
            result_img = Image.fromarray(cv2.cvtColor(result_np, cv2.COLOR_BGR2RGB))
        else:
            result_img = pil_img.copy()

        clean_images.append(result_img)
        elapsed = time.time() - t0
        avg_t = elapsed / (i + 1)
        print(f"  第 {i+1} 页: LaMa 擦除完成 ({i+1}/{len(layout_pages)}, "
              f"avg={avg_t:.1f}s/页)", flush=True)
        _progress("LaMa 擦除", i + 1, len(layout_pages))
        if progress_callback:
            progress_callback(i + 1, len(layout_pages))

    total_t = time.time() - t0
    print(f"[LaMa] 完成 {len(page_images)} 页，总耗时 {total_t:.1f}s，"
          f"平均 {total_t/len(page_images):.1f}s/页", flush=True)
    return clean_images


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
         workers: int = None,
         inpaint_radius: int = DEFAULT_INPAINT_RADIUS,
         lang: str = "ch",
         engine: str = "cv",
         erase_watermark: bool = True):
    """完整 Pipeline（OpenCV Telea 轻量版）。

    Args:
        pdf_path: 输入 PDF
        output_pptx: 输出 PPTX
        tmp_dir: 临时目录
        resume: 是否复用已有 MinerU 输出
        dpi: 渲染 DPI
        workers: 并行进程数（默认自动选择）
        lang: OCR 语言 (ch/en)
        engine: 擦除引擎 (cv/lama)
        erase_watermark: 是否擦除右下角水印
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
        print(f"[Resume] 使用已有 middle.json → {middle_json_path}", flush=True)
    else:
        _progress("MinerU 版面分析", 0, 1)
        middle_json_path = run_mineru(pdf_path, mineru_out, lang=lang)
        _progress("MinerU 版面分析", 1, 1)

    _progress("渲染页面", 0, 1)
    page_images = render_pages(pdf_path, dpi=dpi)
    _progress("渲染页面", 1, 1)
    layout_pages = parse_layout(middle_json_path)

    if len(layout_pages) != len(page_images):
        print(f"[警告] 版面页数({len(layout_pages)}) ≠ 渲染页数({len(page_images)})", flush=True)
        n = min(len(layout_pages), len(page_images))
        layout_pages = layout_pages[:n]
        page_images = page_images[:n]

    clean_images = erase_text_regions(
        page_images, layout_pages,
        n_workers=workers, inpaint_radius=inpaint_radius,
        engine=engine, erase_watermark=erase_watermark)

    # 保存擦除底图 PDF（与 PPTX 同名），供 GUI 标注模式加载
    try:
        import img2pdf, io as _io
        bufs = []
        for img in clean_images:
            buf = _io.BytesIO()
            img.save(buf, format="PNG")
            buf.seek(0)
            bufs.append(buf.getvalue())
        clean_pdf = output_pptx.with_suffix(".pdf")
        clean_pdf.write_bytes(img2pdf.convert(bufs))
        print(f"[存档] 擦除底图 PDF: {clean_pdf}", flush=True)
    except Exception as e:
        print(f"[存档] 擦除底图 PDF 保存失败: {e}", flush=True)

    _progress("组装 PPTX", 0, 1)
    assemble_pptx(clean_images, layout_pages, output_pptx)
    _progress("组装 PPTX", 1, 1)

    print(f"\n✅ 完成！输出: {output_pptx}", flush=True)
    return output_pptx


def annotate_and_rebuild(
    page_images: list,        # 原始渲染图 PIL Image 列表
    clean_images: list,       # 已擦除图 PIL Image 列表
    layout_pages: list,       # parse_layout 输出
    manual_boxes: list[dict], # [{"page_idx": int, "norm_coords": [x0,y0,x1,y1]}, ...]
    output_pptx: Path,
    dpi: int = 150,
    workers: int = None,
    inpaint_radius: int = DEFAULT_INPAINT_RADIUS,
    progress_callback=None,   # fn(page, total, stage) 进度回调
    engine: str = "cv",
    erase_watermark: bool = False,
) -> Path:
    """标注识别 + 重建 PPTX（接版本一流程）。

    用户在 clean_images（擦除后背景）上画框标注漏识别区域，
    本函数从 page_images（原始渲染图）crop 框内区域给 MinerU 分析，
    在 clean_images 上继续擦除，然后添加文本框并保存。

    Args:
        page_images: 原始渲染图列表
        clean_images: 已擦除背景图列表
        layout_pages: 版面分析结果
        manual_boxes: 标注框列表，norm_coords 是 0-1 归一化坐标
        output_pptx: 输出路径
        dpi: 渲染 DPI
        workers: 并行擦除进程数
        inpaint_radius: Telea 扩散半径
        progress_callback: fn(page, total, stage)
        engine: 擦除引擎 (cv/lama)
        erase_watermark: 标注阶段不重复擦水印（首轮已处理）

    Returns:
        输出 PPTX 路径
    """
    import statistics
    import tempfile
    from pathlib import Path

    print(f"\n{'='*50}")
    print(f"[标注重建] 开始处理 {len(manual_boxes)} 个标注框")
    print(f"{'='*50}")

    if len(page_images) != len(layout_pages):
        n = min(len(page_images), len(layout_pages))
        page_images = page_images[:n]
        layout_pages = layout_pages[:n]
        clean_images = clean_images[:n]

    # ── Step 1: 从 page_images crop 框内区域 ──
    crops_info = []
    for box in manual_boxes:
        page_idx = box["page_idx"]
        nx0, ny0, nx1, ny1 = box["norm_coords"]

        if page_idx >= len(page_images):
            continue

        pil_img = page_images[page_idx]
        img_w, img_h = pil_img.size

        px0 = int(nx0 * img_w)
        py0 = int(ny0 * img_h)
        px1 = int(nx1 * img_w)
        py1 = int(ny1 * img_h)
        px0, py0 = max(0, px0), max(0, py0)
        px1, py1 = min(img_w, px1), min(img_h, py1)

        if px1 <= px0 or py1 <= py0:
            continue

        crop_img = pil_img.crop((px0, py0, px1, py1))
        crops_info.append({
            "page_idx": page_idx,
            "crop_img": crop_img,
            "bg_px0": px0, "bg_py0": py0,
            "bg_px1": px1, "bg_py1": py1,
            "img_w": img_w, "img_h": img_h,
        })

    if not crops_info:
        print("[标注重建] ⚠️ 没有有效的框选区域")
        return output_pptx, clean_images

    # ── Step 2: img2pdf 导出临时 PDF ──
    import img2pdf
    tmp_dir = tempfile.mkdtemp(prefix="pdf2pptx_annot_")
    tmp_pdf = Path(tmp_dir) / "crops.pdf"
    crop_bufs = []
    for ci in crops_info:
        buf = io.BytesIO()
        ci["crop_img"].save(buf, format="PNG")
        buf.seek(0)
        crop_bufs.append(buf.getvalue())
    tmp_pdf.write_bytes(img2pdf.convert(crop_bufs))
    print(f"[标注重建] 临时 PDF: {tmp_pdf} ({len(crops_info)} 页)")

    # ── Step 3: MinerU 分析 ──
    print("[标注重建] MinerU 分析中...")
    middle_json = run_mineru(tmp_pdf, Path(tmp_dir), lang="ch")
    crop_layouts = parse_layout(middle_json)
    print(f"[标注重建] MinerU 完成: {len(crop_layouts)} 页版面")

    # ── Step 4: 映射 MinerU text_blocks 回原图坐标 ──
    IOU_THRESHOLD = 0.15
    new_blocks = {}  # page_idx → [block, ...]
    skipped = 0

    for ci, crop_layout in zip(crops_info, crop_layouts):
        page_idx = ci["page_idx"]
        bg_px0, bg_py0 = ci["bg_px0"], ci["bg_py0"]
        bg_px1, bg_py1 = ci["bg_px1"], ci["bg_py1"]
        crop_w_px = bg_px1 - bg_px0
        crop_h_px = bg_py1 - bg_py0
        crop_w_pt, crop_h_pt = crop_layout["page_size"]

        for tb in crop_layout["text_blocks"]:
            bx, by, bx2, by2 = tb["bbox"]

            # PDF pt → crop 像素
            sx = crop_w_px / crop_w_pt if crop_w_pt else 1
            sy = crop_h_px / crop_h_pt if crop_h_pt else 1
            cpx0, cpy0 = bx * sx, by * sy
            cpx1, cpy1 = bx2 * sx, by2 * sy

            # IoU 校验
            inter_x0 = max(0, cpx0)
            inter_y0 = max(0, cpy0)
            inter_x1 = min(crop_w_px, cpx1)
            inter_y1 = min(crop_h_px, cpy1)
            inter_w = max(0, inter_x1 - inter_x0)
            inter_h = max(0, inter_y1 - inter_y0)
            inter_area = inter_w * inter_h
            tb_area = max(1, (cpx1 - cpx0) * (cpy1 - cpy0))
            iou = inter_area / max(1, tb_area + crop_w_px * crop_h_px - inter_area)

            if iou < IOU_THRESHOLD:
                skipped += 1
                print(f"[标注重建] ⚠️ 跳过 IoU={iou:.2f}: \"{tb['text'][:30]}\"")
                continue

            # crop 像素 → 原图像素
            orig_px0 = bg_px0 + cpx0
            orig_py0 = bg_py0 + cpy0
            orig_px1 = bg_px0 + cpx1
            orig_py1 = bg_py0 + cpy1

            # 原图像素 → PDF pt（用于 assemble_pptx 的 bbox）
            pdf_w, pdf_h = layout_pages[page_idx]["page_size"]
            img_w, img_h = ci["img_w"], ci["img_h"]
            scale_to_pdf_x = pdf_w / img_w
            scale_to_pdf_y = pdf_h / img_h
            pdf_bbox = [
                orig_px0 * scale_to_pdf_x,
                orig_py0 * scale_to_pdf_y,
                orig_px1 * scale_to_pdf_x,
                orig_py1 * scale_to_pdf_y,
            ]

            # 颜色：从 page_images 采样
            pil_img = page_images[page_idx]
            color_rgb = _estimate_font_color(
                pil_img, pdf_bbox, (pdf_w, pdf_h), (img_w, img_h))

            # 字号：从 crop 像素行高 → EMU/像素 → pt
            # 1pt = 12700 EMU, EMU/px = slide_w_emu / img_w
            lines = tb.get("lines", [])
            heights_px = []
            for line in lines:
                lb = line.get("bbox", [])
                if lb and len(lb) >= 4:
                    lh = lb[3] - lb[1]
                    if lh > 0:
                        heights_px.append(lh)
            if not heights_px:
                heights_px = [by2 - by]
            h_px = statistics.median(heights_px) if len(heights_px) > 1 else heights_px[0]
            # crop 像素行高 = 原图像素行高（因为是直接 crop）
            # 换算：原图像素 → EMU → pt
            emu_per_px = (layout_pages[page_idx]["page_size"][0] * 12700) / img_w  # 近似
            h_pt = h_px * emu_per_px / 12700
            block_type = tb.get("type", "")
            factor = 0.73 if block_type in ("title", "doc_title", "paragraph_title") else 0.69
            font_size = max(6, min(200, int(h_pt * factor)))

            block = {
                "type": tb.get("type", "text"),
                "bbox": pdf_bbox,
                "text": tb["text"],
                "lines": tb.get("lines", []),
                "font_size": font_size,
                "color_rgb": color_rgb,
                "_manual": True,
            }

            if page_idx not in new_blocks:
                new_blocks[page_idx] = []
            new_blocks[page_idx].append(block)

            print(f"[标注重建] 第{page_idx+1}页: \"{tb['text'][:40]}\" "
                  f"字号≈{font_size}pt 颜色={color_rgb} IoU={iou:.2f}")

    if skipped > 0:
        print(f"[标注重建] ⚠️ IoU 跳过 {skipped} 个 text_block")

    if not new_blocks:
        print("[标注重建] ⚠️ 没有识别到有效文字")
        return output_pptx, clean_images

    # ── Step 5: 合并 text_blocks 到 layout_pages，继续擦除 ──
    for page_idx, blocks in new_blocks.items():
        layout_pages[page_idx]["text_blocks"].extend(blocks)

    # 重新擦除（clean_images 上继续擦除新增区域）
    if progress_callback:
        progress_callback(0, len(clean_images), "擦除新增区域")
    final_images = erase_text_regions(
        clean_images, layout_pages,
        n_workers=workers, inpaint_radius=inpaint_radius,
        engine=engine, erase_watermark=erase_watermark,
    )

    # ── Step 6: 组装 PPTX ──
    if progress_callback:
        progress_callback(0, 1, "组装 PPTX")
    assemble_pptx(final_images, layout_pages, output_pptx)

    # 清理
    try:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    except Exception:
        pass

    print(f"\n[标注重建] ✅ 完成！新增 {sum(len(b) for b in new_blocks.values())} 个文本框")
    print(f"[标注重建] 输出: {output_pptx}")
    return output_pptx, final_images


def main():
    parser = argparse.ArgumentParser(
        description="PDF → 可编辑 PPTX 重建 Pipeline（OpenCV Telea 轻量版）",
    )
    parser.add_argument("pdf", type=Path, help="输入 PDF 路径")
    parser.add_argument("output", type=Path, help="输出 PPTX 路径")
    parser.add_argument("--tmp-dir", type=Path, help="临时工作目录")
    parser.add_argument("--lang", default="ch", help="OCR 语言 (ch/en)")
    parser.add_argument("--dpi", type=int, default=150,
                        help="渲染 DPI (默认150)")
    parser.add_argument("--resume", action="store_true",
                        help="复用已有 MinerU 输出，跳过版面分析")
    parser.add_argument("--workers", type=int, default=None,
                        help="并行进程数（默认自动: min(cpu_count, 页数, 8)）")
    parser.add_argument("--inpaint-radius", type=int, default=DEFAULT_INPAINT_RADIUS,
                        help=f"Telea 扩散半径 px（默认 {DEFAULT_INPAINT_RADIUS}）")
    parser.add_argument("--engine", choices=["cv", "lama"], default="cv",
                        help="擦除引擎: cv=OpenCV Telea（快）, lama=LaMa 深度学习（质量高）")
    parser.add_argument("--no-watermark-erase", action="store_true",
                        help="不擦除右下角固定水印区域")
    args = parser.parse_args()

    if not args.pdf.exists():
        print(f"❌ 文件不存在: {args.pdf}", flush=True)
        sys.exit(1)

    run(args.pdf, args.output.resolve(), args.tmp_dir,
         resume=args.resume, dpi=args.dpi, workers=args.workers,
         inpaint_radius=args.inpaint_radius, lang=args.lang,
         engine=args.engine, erase_watermark=not args.no_watermark_erase)


if __name__ == "__main__":
    main()
