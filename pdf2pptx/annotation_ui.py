#!/usr/bin/env python3
"""
标注模式 UI (v3 — 基于版本一中间产物)
=====================================
显示擦除后的干净背景图，支持画框标注漏识别文字。
- 16:9 固定比例显示完整幻灯片，无滚动条
- 窗口缩放时幻灯片等比缩放
- 归一化坐标 (0-1)，用户画框标注漏识别文字区域
- 一键 OCR 识别 → 擦除背景图文字 → 添加新文本框 → 保存新 PPTX

交互：
  - 鼠标拖拽画框（红色虚线）
  - 点击框选中（蓝色高亮），Delete 删除
  - ← → 翻页
  - 鼠标滚轮翻页
  - Command+Z / Ctrl+Z 撤销
  - Esc: 有选中框 → 取消选中；无选中框 → 退出标注模式
"""

# Copyright (c) 2026 Doral · Apache-2.0 · github.com/Doral2026/Doral-pdf-to-pptx
__author__ = "Doral"

import copy
import tkinter as tk
from pathlib import Path
from tkinter import messagebox
from typing import Optional

from PIL import Image, ImageTk


# ─── 颜色方案 (iOS 蓝统一风格) ───
COLORS = {
    "bg":              "#ffffff",
    "text":            "#1a1a2e",
    "text_secondary":  "#6e7681",
    "accent":          "#007aff",
    "accent_hover":    "#0062cc",
    "success":         "#2ea043",
    "danger":          "#cf222e",
    "border":          "#d0d7de",
    "card_bg":         "#f6f8fa",
    "box_drawing":     "#e53e3e",
    "box_normal":      "#f56565",
    "box_selected":    "#007aff",
    "ocr_overlay":     "#007aff",
    # 按钮样式
    "btn_primary":         "#007aff",
    "btn_primary_hover":   "#0062cc",
    "btn_secondary":       "#e5e5ea",
    "btn_secondary_hover": "#d1d1d6",
    "btn_secondary_fg":    "#1a1a2e",
    "btn_ghost":           "#ffffff",
    "btn_ghost_hover":     "#f1f3f5",
    "btn_ghost_fg":        "#007aff",
    "btn_ghost_border":    "#c7c7cc",
}

# ─── 按钮样式工厂 ───
def _btn_primary(parent, text, command, font=None, state=tk.NORMAL, padx=14, pady=5):
    font = font or ("Helvetica", 11, "bold")
    return tk.Button(
        parent, text=text, font=font,
        bg=COLORS["btn_primary"], fg="white",
        activebackground=COLORS["btn_primary_hover"], activeforeground="white",
        relief=tk.FLAT, cursor="hand2",
        command=command, state=state, padx=padx, pady=pady,
    )

def _btn_secondary(parent, text, command, font=None, state=tk.NORMAL, padx=14, pady=5):
    font = font or ("Helvetica", 11)
    return tk.Button(
        parent, text=text, font=font,
        bg=COLORS["btn_secondary"], fg=COLORS["btn_secondary_fg"],
        activebackground=COLORS["btn_secondary_hover"], activeforeground=COLORS["btn_secondary_fg"],
        relief=tk.FLAT, cursor="hand2",
        command=command, state=state, padx=padx, pady=pady,
    )

def _btn_ghost(parent, text, command, font=None, state=tk.NORMAL, padx=12, pady=4):
    font = font or ("Helvetica", 11)
    return tk.Button(
        parent, text=text, font=font,
        bg=COLORS["btn_ghost"], fg=COLORS["btn_ghost_fg"],
        activebackground=COLORS["btn_ghost_hover"], activeforeground=COLORS["btn_ghost_fg"],
        relief=tk.FLAT, cursor="hand2",
        highlightbackground=COLORS["btn_ghost_border"], highlightthickness=1,
        command=command, state=state, padx=padx, pady=pady,
    )

OVERLAY_ALPHA = 0.15  # 已识别文本框叠加透明度


# ═════════════════════════════════════════════════════════════
# 标注面板
# ═════════════════════════════════════════════════════════════

class AnnotationPanel(tk.Frame):
    """标注面板（基于版本一中间产物）。

    显示擦除后的干净背景图，支持画框标注漏识别文字。
    """

    def __init__(self, parent,
                 images: list,           # PIL Image 列表（clean_images）
                 output_name: str = "annotated.pptx",
                 on_back=None, on_recognize=None):
        """
        Args:
            parent: 父 tk 容器
            images: 擦除后背景图列表（PIL Image）
            output_name: 输出文件名
            on_back: 返回按钮回调
            on_recognize: 识别标注回调 fn(manual_boxes)
                manual_boxes: [{"page_idx": int, "norm_coords": [x0,y0,x1,y1]}, ...]
                norm_coords 是 0-1 归一化坐标
        """
        super().__init__(parent, bg=COLORS["bg"])
        self.images = images
        self.on_back = on_back
        self.on_recognize = on_recognize
        self.output_name = output_name

        # ── 加载图片 ──
        self.slides_data: list[dict] = []
        self.total_pages: int = 0
        self._load_images()

        # ── 显示状态 ──
        self.current_page = 0
        self.display_w: int = 0
        self.display_h: int = 0
        self.bg_image_scaled: Optional[Image.Image] = None
        self.page_tk_image: Optional[ImageTk.PhotoImage] = None

        # ── 标注框 (归一化坐标 0-1) ──
        self.boxes: dict[int, list[dict]] = {i: [] for i in range(self.total_pages)}
        self._box_counter = 0

        # ── 撤销栈 ──
        self._undo_stack: list[dict] = []

        # ── 选中状态 ──
        self.selected_box: Optional[dict] = None
        self.selected_page: int = -1

        # ── 画框状态 ──
        self.drawing = False
        self.draw_start = (0, 0)
        self.draw_rect_id: Optional[int] = None
        self._dragging_box = False
        self._drag_offset = (0, 0)

        # ── 构建 UI ──
        self._build_toolbar()
        self._build_canvas()
        self._bind_events()

        # 延迟渲染第一页（等 Canvas 获得实际尺寸）
        self.after(100, self._initial_show)

    # ═══════════════════════════════════════════
    # 图片加载
    # ═══════════════════════════════════════════

    def _load_images(self):
        """加载 PIL Image 列表为幻灯片数据。"""
        for img in self.images:
            if img is None:
                img = Image.new("RGB", (1920, 1080), color=(255, 255, 255))
            self.slides_data.append({
                "bg_image": img,
            })
        self.total_pages = len(self.slides_data)

    # ═══════════════════════════════════════════
    # UI 构建
    # ═══════════════════════════════════════════

    def _build_toolbar(self):
        """工具栏：返回 + 翻页 + 提示 + 识别按钮。"""
        bar = tk.Frame(self, bg=COLORS["bg"], padx=12, pady=8)
        bar.pack(fill=tk.X)

        # 返回
        _btn_secondary(
            bar, "← 返回", self._on_back,
            font=("Helvetica", 11), padx=12, pady=4,
        ).pack(side=tk.LEFT, padx=(0, 16))

        tk.Frame(bar, bg=COLORS["border"], width=1).pack(
            side=tk.LEFT, fill=tk.Y, padx=(0, 16))

        # 翻页
        self.prev_btn = _btn_secondary(
            bar, "◀", self._prev_page,
            font=("Helvetica", 13), padx=8, pady=2,
        )
        self.prev_btn.pack(side=tk.LEFT, padx=(0, 4))

        self.page_label = tk.Label(
            bar, text=f"第 1 / {self.total_pages} 页",
            font=("Helvetica", 12, "bold"),
            fg=COLORS["text"], bg=COLORS["bg"], width=14,
        )
        self.page_label.pack(side=tk.LEFT, padx=(0, 4))

        self.next_btn = _btn_secondary(
            bar, "▶", self._next_page,
            font=("Helvetica", 13), padx=8, pady=2,
        )
        self.next_btn.pack(side=tk.LEFT, padx=(0, 16))

        tk.Frame(bar, bg=COLORS["border"], width=1).pack(
            side=tk.LEFT, fill=tk.Y, padx=(0, 16))

        # 提示
        self.hint_label = tk.Label(
            bar, text="拖拽画框标注漏识别文字",
            font=("Helvetica", 10),
            fg=COLORS["text_secondary"], bg=COLORS["bg"],
        )
        self.hint_label.pack(side=tk.LEFT, padx=(0, 8))

        # 框计数
        self.box_count_label = tk.Label(
            bar, text="",
            font=("Helvetica", 10, "bold"),
            fg=COLORS["accent"], bg=COLORS["bg"],
        )
        self.box_count_label.pack(side=tk.LEFT)

        # 输出路径
        self.output_label = tk.Label(
            bar, text=f"→ {self.output_name}",
            font=("Helvetica", 9),
            fg=COLORS["text_secondary"], bg=COLORS["bg"],
        )
        self.output_label.pack(side=tk.LEFT, padx=(12, 0))

        # 识别按钮
        self.recognize_btn = _btn_primary(
            bar, "🔍 识别标注", self._on_recognize,
            font=("Helvetica", 11, "bold"), padx=14, pady=4,
            state=tk.DISABLED,
        )
        self.recognize_btn.pack(side=tk.RIGHT)
        # 按钮禁用时也能显示提示
        self.recognize_btn.bind("<Button-1>", self._on_disabled_btn_click, add="+")

    def _build_canvas(self):
        """构建 Canvas 容器（无滚动条，16:9 居中）。"""
        self.canvas_frame = tk.Frame(
            self, bg="#e8eaed",
            highlightbackground=COLORS["border"], highlightthickness=1,
        )
        self.canvas_frame.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 8))

        self.canvas = tk.Canvas(
            self.canvas_frame,
            bg="#e8eaed",
            highlightthickness=0,
            cursor="crosshair",
        )
        # 使用 place 居中，尺寸由 _on_resize 动态计算
        self.canvas.place(relx=0.5, rely=0.5, anchor=tk.CENTER)

        self.canvas_frame.bind("<Configure>", self._on_resize)

        # 右键菜单
        self.context_menu = tk.Menu(self, tearoff=0)
        self.context_menu.add_command(label="删除此框", command=self._delete_selected)

    def _bind_events(self):
        """绑定鼠标和键盘事件。"""
        c = self.canvas

        c.bind("<ButtonPress-1>", self._on_mouse_down)
        c.bind("<B1-Motion>", self._on_mouse_drag)
        c.bind("<ButtonRelease-1>", self._on_mouse_up)

        c.bind("<Button-2>", self._on_right_click)
        c.bind("<Button-3>", self._on_right_click)

        # 键盘翻页
        self.bind_all("<Left>", lambda e: self._prev_page())
        self.bind_all("<Right>", lambda e: self._next_page())
        self.bind_all("<Delete>", lambda e: self._delete_selected())
        self.bind_all("<BackSpace>", lambda e: self._delete_selected())
        self.bind_all("<Escape>", self._on_escape)

        # 撤销: macOS Command+Z, Windows/Linux Ctrl+Z
        self.bind_all("<Command-z>", lambda e: self._undo())
        self.bind_all("<Control-z>", lambda e: self._undo())

        # 鼠标滚轮翻页
        # macOS: Button-4 (上滚), Button-5 (下滚)
        c.bind("<Button-4>", lambda e: self._prev_page())
        c.bind("<Button-5>", lambda e: self._next_page())
        # Windows/Linux: MouseWheel
        c.bind("<MouseWheel>", self._on_mouse_wheel)

    def _on_mouse_wheel(self, event):
        """Windows/Linux 鼠标滚轮翻页。"""
        if event.delta > 0:
            self._prev_page()
        else:
            self._next_page()

    # ═══════════════════════════════════════════
    # 撤销
    # ═══════════════════════════════════════════

    def _push_undo(self):
        """将当前状态压入撤销栈。"""
        snapshot = {
            "boxes": copy.deepcopy(self.boxes),
            "counter": self._box_counter,
        }
        self._undo_stack.append(snapshot)
        # 限制栈大小
        if len(self._undo_stack) > 50:
            self._undo_stack.pop(0)

    def _undo(self):
        """撤销上一个操作。"""
        if not self._undo_stack:
            return
        snapshot = self._undo_stack.pop()
        self.boxes = snapshot["boxes"]
        self._box_counter = snapshot["counter"]
        self._clear_selection()
        self._redraw_page()
        self._update_box_count()
        print(f"[AnnotationUI] 撤销: boxes={sum(len(bs) for bs in self.boxes.values())}")

    # ═══════════════════════════════════════════
    # 响应式显示 (16:9)
    # ═══════════════════════════════════════════

    def _initial_show(self):
        """首次显示：触发一次 resize 计算然后显示第一页。"""
        self._on_resize()

    def _on_resize(self, event=None):
        """窗口大小变化 → 重新计算 16:9 显示区域。"""
        frame_w = self.canvas_frame.winfo_width()
        frame_h = self.canvas_frame.winfo_height()

        if frame_w < 50 or frame_h < 50:
            return

        target_ratio = 16 / 9
        frame_ratio = frame_w / frame_h

        if frame_ratio > target_ratio:
            # 容器太宽 → 以高度为准
            display_h = max(56, frame_h - 20)
            display_w = int(display_h * target_ratio)
        else:
            # 容器太窄 → 以宽度为准
            display_w = max(100, frame_w - 20)
            display_h = int(display_w / target_ratio)

        if display_w == self.display_w and display_h == self.display_h:
            return  # 尺寸没变，跳过

        self.display_w = display_w
        self.display_h = display_h

        self.canvas.place(
            width=display_w, height=display_h,
            relx=0.5, rely=0.5, anchor=tk.CENTER,
        )
        self.canvas.configure(width=display_w, height=display_h)

        self._redraw_page()

    def _redraw_page(self):
        """渲染当前页：缩放背景图 + 绘制已有文本框 + 绘制标注框。"""
        if self.display_w <= 0 or self.display_h <= 0:
            return

        page_idx = self.current_page
        if page_idx >= len(self.slides_data):
            return

        slide_data = self.slides_data[page_idx]
        bg_original = slide_data["bg_image"]
        if bg_original is None:
            return

        # 缩放背景图到 16:9 显示尺寸（拉伸填满）
        self.bg_image_scaled = bg_original.resize(
            (self.display_w, self.display_h), Image.LANCZOS)
        self.page_tk_image = ImageTk.PhotoImage(self.bg_image_scaled)

        self.canvas.delete("all")
        self.canvas.create_image(
            0, 0, anchor=tk.NW,
            image=self.page_tk_image, tags=("bg",))

        # 绘制标注框
        for box in self.boxes.get(page_idx, []):
            self._draw_box(box)

    def _draw_box(self, box: dict):
        """在 Canvas 上绘制一个标注框。"""
        x0, y0, x1, y1 = self._norm_to_display(box["norm_coords"])
        is_selected = (self.selected_box is not None
                       and self.selected_box["id"] == box["id"])

        color = COLORS["box_selected"] if is_selected else COLORS["box_normal"]
        width = 2 if is_selected else 1

        cid = self.canvas.create_rectangle(
            x0, y0, x1, y1,
            outline=color, width=width,
            dash=() if is_selected else (6, 3),
            tags=("box", box["id"]),
        )
        box["canvas_id"] = cid

    def _redraw_boxes(self):
        """重绘当前页所有标注框。"""
        self.canvas.delete("box")
        for box in self.boxes.get(self.current_page, []):
            self._draw_box(box)

    # ═══════════════════════════════════════════
    # 坐标转换 (归一化 ↔ 显示像素)
    # ═══════════════════════════════════════════

    def _norm_to_display(self, norm_coords):
        """归一化 (0-1) → 显示像素。"""
        x0, y0, x1, y1 = norm_coords
        return (x0 * self.display_w, y0 * self.display_h,
                x1 * self.display_w, y1 * self.display_h)

    def _display_to_norm(self, px_coords):
        """显示像素 → 归一化 (0-1)。"""
        x0, y0, x1, y1 = px_coords
        return (max(0, min(1, x0 / self.display_w)),
                max(0, min(1, y0 / self.display_h)),
                max(0, min(1, x1 / self.display_w)),
                max(0, min(1, y1 / self.display_h)))

    # ═══════════════════════════════════════════
    # 鼠标交互（画框 / 选中 / 拖拽）
    # ═══════════════════════════════════════════

    def _on_mouse_down(self, event):
        x, y = event.x, event.y

        # 检查是否点击了已有标注框
        for box in reversed(self.boxes.get(self.current_page, [])):
            dx0, dy0, dx1, dy1 = self._norm_to_display(box["norm_coords"])
            if dx0 <= x <= dx1 and dy0 <= y <= dy1:
                self._select_box(box)
                self._drag_offset = (x - dx0, y - dy0)
                self._dragging_box = True
                return

        # 没点到框 → 取消选中，开始画新框
        self._clear_selection()
        self._dragging_box = False
        self.drawing = True
        self.draw_start = (x, y)
        self.draw_rect_id = self.canvas.create_rectangle(
            x, y, x, y,
            outline=COLORS["box_drawing"],
            width=1, dash=(6, 3),
            tags=("drawing",),
        )

    def _on_mouse_drag(self, event):
        x, y = event.x, event.y

        if self._dragging_box and self.selected_box:
            ox, oy = self._drag_offset
            new_x0 = x - ox
            new_y0 = y - oy
            dx0, dy0, dx1, dy1 = self._norm_to_display(self.selected_box["norm_coords"])
            w = dx1 - dx0
            h = dy1 - dy0
            # 限制在显示范围内
            new_x0 = max(0, min(new_x0, self.display_w - w))
            new_y0 = max(0, min(new_y0, self.display_h - h))
            self.selected_box["norm_coords"] = self._display_to_norm(
                (new_x0, new_y0, new_x0 + w, new_y0 + h))
            self._redraw_boxes()

        elif self.drawing and self.draw_rect_id:
            sx, sy = self.draw_start
            self.canvas.coords(self.draw_rect_id, sx, sy, x, y)

    def _on_mouse_up(self, event):
        self._dragging_box = False

        if not self.drawing:
            return

        self.drawing = False
        self.canvas.delete("drawing")
        self.draw_rect_id = None

        x, y = event.x, event.y
        sx, sy = self.draw_start
        x0, x1 = sorted([sx, x])
        y0, y1 = sorted([sy, y])

        # 最小尺寸过滤
        if x1 - x0 < 10 or y1 - y0 < 10:
            return

        # 撤销快照（画框前）
        self._push_undo()

        # 转为归一化坐标存储
        norm_coords = self._display_to_norm((x0, y0, x1, y1))
        self._box_counter += 1
        new_box = {
            "id": f"box_{self._box_counter}",
            "norm_coords": norm_coords,
            "canvas_id": None,
        }
        self.boxes[self.current_page].append(new_box)
        self._draw_box(new_box)
        self._select_box(new_box)
        self._update_box_count()
        print(f"[AnnotationUI] 新框: page={self.current_page}, norm={norm_coords}, total_boxes={sum(len(bs) for bs in self.boxes.values())}")

    def _on_right_click(self, event):
        x, y = event.x, event.y
        for box in reversed(self.boxes.get(self.current_page, [])):
            dx0, dy0, dx1, dy1 = self._norm_to_display(box["norm_coords"])
            if dx0 <= x <= dx1 and dy0 <= y <= dy1:
                self._select_box(box)
                self.context_menu.tk_popup(event.x_root, event.y_root)
                return

    # ═══════════════════════════════════════════
    # 框管理
    # ═══════════════════════════════════════════

    def _select_box(self, box: dict):
        self.selected_box = box
        self.selected_page = self.current_page
        self._redraw_boxes()

    def _clear_selection(self):
        if self.selected_box:
            self.selected_box = None
            self.selected_page = -1
            self._redraw_boxes()

    def _delete_selected(self):
        if not self.selected_box:
            return
        # 撤销快照（删除前）
        self._push_undo()
        page_boxes = self.boxes.get(self.current_page, [])
        if self.selected_box in page_boxes:
            page_boxes.remove(self.selected_box)
        self.selected_box = None
        self.selected_page = -1
        self._redraw_boxes()
        self._update_box_count()

    def _update_box_count(self):
        total = sum(len(bs) for bs in self.boxes.values())
        if total > 0:
            self.box_count_label.configure(text=f"({total} 个框)")
            self.recognize_btn.configure(state=tk.NORMAL)
        else:
            self.box_count_label.configure(text="")
            self.recognize_btn.configure(state=tk.DISABLED)

    # ═══════════════════════════════════════════
    # 页面导航
    # ═══════════════════════════════════════════

    def _show_page(self, page_idx: int):
        if page_idx < 0 or page_idx >= self.total_pages:
            return
        self.current_page = page_idx
        self._clear_selection()
        self.page_label.configure(text=f"第 {page_idx + 1} / {self.total_pages} 页")
        self._redraw_page()

    def _prev_page(self):
        if self.current_page > 0:
            self._show_page(self.current_page - 1)

    def _next_page(self):
        if self.current_page < self.total_pages - 1:
            self._show_page(self.current_page + 1)

    # ═══════════════════════════════════════════
    # 按钮回调
    # ═══════════════════════════════════════════

    def _on_escape(self, event=None):
        """Esc: 有选中框 → 取消选中；无选中框 → 退出标注。"""
        if self.selected_box:
            self._clear_selection()
        else:
            self._on_back()

    def _on_back(self):
        """返回转换界面。"""
        self.unbind_all("<Left>")
        self.unbind_all("<Right>")
        self.unbind_all("<Delete>")
        self.unbind_all("<BackSpace>")
        self.unbind_all("<Escape>")
        self.unbind_all("<Command-z>")
        self.unbind_all("<Control-z>")
        if self.on_back:
            self.on_back()

    def _on_recognize(self):
        """收集所有标注框，调用回调。"""
        import traceback
        try:
            manual_boxes = []
            for page_idx, boxes in self.boxes.items():
                for box in boxes:
                    manual_boxes.append({
                        "page_idx": page_idx,
                        "norm_coords": list(box["norm_coords"]),
                    })

            if not manual_boxes:
                messagebox.showinfo("无标注", "请先在页面上拖拽画框，标注漏识别的文字区域")
                return

            if self.on_recognize:
                self.recognize_btn.configure(state=tk.DISABLED, text="⏳ 识别中...")
                self.on_recognize(manual_boxes)
            else:
                messagebox.showwarning("内部错误", "on_recognize 回调未设置")
        except Exception as e:
            messagebox.showerror("识别错误", f"启动识别失败:\n{e}\n{traceback.format_exc()}")

    def _on_disabled_btn_click(self, event=None):
        """按钮禁用时点击给出提示。"""
        if str(self.recognize_btn.cget("state")) == "disabled":
            total = sum(len(bs) for bs in self.boxes.values())
            if total == 0:
                messagebox.showinfo("提示", "请先在幻灯片上拖拽鼠标画框，标注漏识别的文字区域\n\n画框后按钮会自动启用")

    def on_recognition_done(self, success: bool):
        """识别完成回调。"""
        self.recognize_btn.configure(
            state=tk.NORMAL if not success else tk.DISABLED,
            text="🔍 识别标注",
        )
        if success:
            self.boxes = {i: [] for i in range(self.total_pages)}
            self._box_counter = 0
            self._undo_stack.clear()
            self._clear_selection()
            self._show_page(self.current_page)
            self._update_box_count()
