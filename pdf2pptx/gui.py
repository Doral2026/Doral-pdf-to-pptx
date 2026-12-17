#!/usr/bin/env python3
"""
PDF → PPTX 转换器 GUI (v3 — 便携分发版)
=====================================
- 自适应运行环境：便携包 / 开发目录均可启动，无硬编码路径
- 批量队列：支持一次拖入多个 PDF，顺序转换
- 子进程流水线：实时进度条 + 真正可用的取消
- 设置持久化：DPI / 语言 / 引擎 / 水印擦除 / 输出目录
- 启动自检：MinerU、模型、LaMa 权重缺失时给出可操作的提示
- 标注模式：转换完成后补标漏识别区域，版本化存档

技术栈: tkinter + tkinterdnd2 (拖拽支持)
"""

# Copyright (c) 2026 Doral · Apache-2.0 · github.com/Doral2026/Doral-pdf-to-pptx
__author__ = "Doral"

import json
import os
import queue
import signal
import subprocess
import sys
import threading
import time
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from tkinterdnd2 import DND_FILES, TkinterDnD

# ─── 项目路径 ───
_PROJECT_DIR = Path(__file__).resolve().parent
_BUNDLE_ROOT = Path(os.environ.get("PDF2PPTX_BUNDLE_ROOT", "") or _PROJECT_DIR.parent)
PIPELINE_CV_SCRIPT = _PROJECT_DIR / "pipeline_cv.py"

# ─── 配置持久化 ───
CONFIG_DIR = Path.home() / "Library" / "Application Support" / "PDF转PPTX"
CONFIG_FILE = CONFIG_DIR / "config.json"
DEFAULT_DPI = 150

# ─── 颜色方案 (iOS 蓝统一风格) ───
COLORS = {
    "bg":              "#ffffff",
    "card_bg":         "#f6f8fa",
    "card_border":     "#d0d7de",
    "text":            "#1a1a2e",
    "text_secondary":  "#6e7681",
    "accent":          "#007aff",
    "success":         "#2ea043",
    "danger":          "#cf222e",
    "warn":            "#b8860b",
    "warn_bg":         "#fff8e1",
    "log_bg":          "#0d1117",
    "log_fg":          "#c9d1d9",
    "log_ts":          "#58a6ff",
    "log_warn":        "#d29922",
    "log_error":       "#f85149",
    "log_success":     "#3fb950",
    "btn_primary":         "#007aff",
    "btn_primary_hover":   "#0062cc",
}


def _btn_primary(parent, text, command, font=None, state=tk.NORMAL, padx=14, pady=5):
    """主按钮：iOS 蓝背景白字"""
    font = font or ("Helvetica", 11, "bold")
    return tk.Button(
        parent, text=text, font=font,
        bg=COLORS["btn_primary"], fg="white",
        activebackground=COLORS["btn_primary_hover"], activeforeground="white",
        relief=tk.FLAT, cursor="hand2",
        command=command, state=state, padx=padx, pady=pady,
    )


def _card(parent, bg=COLORS["card_bg"]):
    """创建统一风格的卡片容器"""
    return tk.Frame(parent, bg=bg, highlightbackground=COLORS["card_border"], highlightthickness=1)


class PDF2PPTXApp:
    """PDF → PPTX 转换器 GUI (便携分发版)"""

    def __init__(self):
        self.root = TkinterDnD.Tk()
        self.root.title("PDF → PPTX 转换器")
        self.root.geometry("1100x820")
        self.root.minsize(920, 640)
        self.root.configure(bg=COLORS["bg"])

        # ttk 样式：macOS 上强制按钮颜色
        self._style = ttk.Style()
        for name, bg, fg, bold in (
            ("Black.TButton", "#1a1a2e", "white", False),
            ("BlackBold.TButton", "#1a1a2e", "white", True),
        ):
            self._style.configure(name, background=bg, foreground=fg,
                                  borderwidth=0, focuscolor="none",
                                  font=("Helvetica", 11, "bold") if bold else ("Helvetica", 11))
            self._style.map(name,
                background=[("active", "#000000"), ("disabled", "#4a4a5e")],
                foreground=[("active", fg), ("disabled", "#888888")],
            )

        # ── 状态 ──
        self.config = self._load_config()

        self.queue_pdfs: list[Path] = []       # 待转换队列
        self.queue_total: int = 0              # 本轮队列总数（用于 n/m 显示）
        self.current_pdf: Path | None = None   # 正在转换的 PDF
        self.pdf_path: Path | None = None      # 当前上下文 PDF（标注用）
        self.output_dir: Path | None = None
        self.last_output: Path | None = None

        # 标注中间产物
        self._page_images: list = []
        self._clean_images: list = []
        self._layout_pages: list = []

        # 存档/版本管理
        self.archive_dir: Path | None = None
        self.version_counter: int = 0
        self._timestamp_str: str = ""

        # 进程控制
        self.process: subprocess.Popen | None = None
        self.running = False
        self.start_time: float | None = None
        self.log_queue: queue.Queue = queue.Queue()

        # 标注模式
        self.annotation_panel = None
        self._is_annotation_mode = False

        self._build_ui()
        self._poll_log()
        self.root.bind("<Escape>", self._toggle_zoom)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        self.root.after(300, self._env_check)

    # ═══════════════════════════════════════════
    # 设置持久化
    # ═══════════════════════════════════════════

    def _load_config(self) -> dict:
        defaults = {"dpi": DEFAULT_DPI, "lang": "ch", "engine": "cv",
                    "erase_watermark": True, "output_dir": ""}
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            defaults.update({k: v for k, v in data.items() if k in defaults})
        except Exception:
            pass
        return defaults

    def _save_config(self):
        try:
            CONFIG_DIR.mkdir(parents=True, exist_ok=True)
            self.config.update({
                "dpi": int(self.dpi_var.get()),
                "lang": self.lang_var.get(),
                "engine": self.engine_var.get(),
                "erase_watermark": bool(self.watermark_var.get()),
                "output_dir": str(self.output_dir) if self.output_dir else "",
            })
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(self.config, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    # ═══════════════════════════════════════════
    # 启动自检
    # ═══════════════════════════════════════════

    def _env_check(self):
        """检查运行环境，问题给可操作提示，正常则静默。"""
        problems = []

        mineru_bin = Path(sys.executable).parent / "mineru"
        mineru_path = mineru_bin if mineru_bin.exists() else None
        if not mineru_path:
            import shutil as _sh
            mineru_path = _sh.which("mineru")
        if not mineru_path:
            problems.append("未找到 MinerU 转换引擎 — 请确认是从完整安装包解压后使用（目录内应有 runtime/ 文件夹）")

        mineru_config = _BUNDLE_ROOT / "mineru.json"
        if mineru_config.exists():
            try:
                cfg = json.loads(mineru_config.read_text(encoding="utf-8"))
                models_dir = Path(cfg.get("models-dir", {}).get("pipeline", ""))
                if not models_dir.is_absolute():
                    models_dir = _BUNDLE_ROOT / models_dir
                if not models_dir.exists():
                    problems.append(f"版面分析模型缺失（{models_dir.name}）— 请从完整安装包解压，勿单独拷贝文件")
            except Exception:
                pass

        if problems:
            self._show_env_banner(problems)
            self._log_warn("[环境检查] 发现问题:")
            for p in problems:
                self._log_warn(f"  • {p}")
        else:
            self._log_success("[环境检查] MinerU 引擎与模型就绪 ✅")

        if not (self._find_lama_model()):
            self._log("[环境检查] LaMa 权重未找到 — 「LaMa」引擎不可用，OpenCV 引擎不受影响")

    def _find_lama_model(self) -> str | None:
        for c in (_PROJECT_DIR / "models" / "big-lama.pt",
                  _BUNDLE_ROOT / "models" / "big-lama.pt"):
            if c.exists():
                return str(c)
        return None

    def _show_env_banner(self, problems: list):
        """在进度条上方显示琥珀色警告条"""
        self.env_banner = tk.Frame(self.progress_bar.master, bg=COLORS["warn_bg"],
                                   highlightbackground=COLORS["warn"], highlightthickness=1)
        msg = "\n".join(f"⚠️  {p}" for p in problems)
        tk.Label(self.env_banner, text=msg, font=("Helvetica", 10),
                 fg="#7a5b00", bg=COLORS["warn_bg"], justify=tk.LEFT,
                 anchor=tk.W).pack(fill=tk.X, padx=10, pady=6)
        self.env_banner.pack(fill=tk.X, side=tk.TOP, pady=(0, 6), before=self.progress_bar)

    # ═══════════════════════════════════════════
    # UI 构建 (grid 三栏布局)
    # ═══════════════════════════════════════════

    def _build_ui(self):
        main = tk.Frame(self.root, bg=COLORS["bg"], padx=16, pady=12)
        main.pack(fill=tk.BOTH, expand=True)
        main.grid_columnconfigure(0, weight=1)   # 左侧列 (输入+输出)
        main.grid_columnconfigure(1, weight=2)   # 右侧列（日志）
        main.grid_rowconfigure(3, weight=1)      # 标注区行扩展

        # ── Row 0 左: 输入+输出（上下叠放） ──
        left_top = tk.Frame(main, bg=COLORS["bg"])
        left_top.grid(row=0, column=0, sticky="nsew", padx=(0, 8), pady=(0, 8))
        left_top.grid_rowconfigure(0, weight=2)
        left_top.grid_rowconfigure(1, weight=1)
        left_top.grid_columnconfigure(0, weight=1)

        self._build_input_card(left_top, row=0, col=0)
        self._build_output_card(left_top, row=1, col=0)

        # ── Row 0 右: 日志框 ──
        self._build_log_card(main, row=0, col=1)

        # ── Row 1: 选项行 ──
        self._build_options(main, row=1)

        # ── Row 2: 进度条 ──
        self._build_progress(main, row=2)

        # ── Row 3: 标注/预览区 ──
        self._build_preview_area(main, row=3)

        # ── Row 4: 底部按钮 ──
        self._build_bottom(main, row=4)

    def _build_input_card(self, parent, row, col):
        """左上: 输入位置卡片（拖放 + 队列） + 历史版本"""
        card = _card(parent)
        card.grid(row=row, column=col, sticky="nsew", pady=(0, 4))
        card.grid_columnconfigure(0, weight=2)
        card.grid_columnconfigure(1, weight=1)
        card.grid_rowconfigure(0, weight=1)

        # ── 左列: 拖放/点击区 + 队列 ──
        left_col = tk.Frame(card, bg=COLORS["card_bg"])
        left_col.grid(row=0, column=0, sticky="nsew", padx=(0, 4))

        tk.Label(left_col, text="📄 输入位置", font=("Helvetica", 11, "bold"),
                 fg=COLORS["text"], bg=COLORS["card_bg"]).pack(pady=(10, 4), padx=12, anchor=tk.W)

        self.input_drop = tk.Frame(
            left_col, bg="#f8f9fb",
            highlightbackground=COLORS["card_border"], highlightthickness=1,
            cursor="hand2",
        )
        self.input_drop.pack(fill=tk.X, padx=12, pady=(0, 8), ipady=8)

        self.input_label = tk.Label(
            self.input_drop, text="拖拽 PDF 到此处\n（支持多个文件批量转换）",
            font=("Helvetica", 10), fg=COLORS["text_secondary"], bg="#f8f9fb",
            justify=tk.CENTER,
        )
        self.input_label.pack(expand=True)

        self.input_drop.drop_target_register(DND_FILES)
        self.input_drop.dnd_bind("<<Drop>>", self._on_drop)
        self.input_drop.dnd_bind("<<DragEnter>>", self._on_drag_enter)
        self.input_drop.dnd_bind("<<DragLeave>>", self._on_drag_leave)
        self.input_drop.bind("<Button-1>", lambda e: self._browse_pdf())
        self.input_label.bind("<Button-1>", lambda e: self._browse_pdf())

        # 队列列表
        queue_bar = tk.Frame(left_col, bg=COLORS["card_bg"])
        queue_bar.pack(fill=tk.X, padx=12, pady=(0, 4))
        tk.Label(queue_bar, text="转换队列", font=("Helvetica", 9, "bold"),
                 fg=COLORS["text_secondary"], bg=COLORS["card_bg"]).pack(side=tk.LEFT)
        self.clear_queue_btn = tk.Label(
            queue_bar, text="清空", font=("Helvetica", 9),
            fg=COLORS["accent"], bg=COLORS["card_bg"], cursor="hand2",
        )
        self.clear_queue_btn.pack(side=tk.RIGHT)
        self.clear_queue_btn.bind("<Button-1>", lambda e: self._clear_queue())

        self.queue_listbox = tk.Listbox(
            left_col, height=3, font=("Helvetica", 9),
            bg="#f8f9fb", relief=tk.FLAT, highlightthickness=1,
            highlightbackground=COLORS["card_border"],
        )
        self.queue_listbox.pack(fill=tk.X, padx=12, pady=(0, 10))

        # ── 右列: 历史版本 ──
        right_col = tk.Frame(card, bg=COLORS["card_bg"])
        right_col.grid(row=0, column=1, sticky="nsew", padx=(4, 0))
        right_col.grid_rowconfigure(0, weight=0)
        right_col.grid_rowconfigure(1, weight=1)
        right_col.grid_columnconfigure(0, weight=1)

        tk.Label(right_col, text="📚 历史版本", font=("Helvetica", 10, "bold"),
                 fg=COLORS["text"], bg=COLORS["card_bg"]).grid(
            row=0, column=0, sticky="w", pady=(10, 4), padx=6)

        self.archive_combo = ttk.Combobox(
            right_col, state="disabled", font=("Helvetica", 9),
        )
        self.archive_combo.set("暂无存档")
        self.archive_combo.grid(row=1, column=0, sticky="ew", padx=6, pady=(0, 4))

        self.load_archive_btn = ttk.Button(
            right_col, text="加载标注", command=self._load_archive_for_annotation,
            style="Black.TButton",
        )
        self.load_archive_btn.grid(row=2, column=0, sticky="ew", padx=6, pady=(0, 10))
        self.load_archive_btn.state(["disabled"])

    def _build_output_card(self, parent, row, col):
        """左下: 输出位置卡片"""
        card = _card(parent)
        card.grid(row=row, column=col, sticky="nsew", pady=(4, 0))

        tk.Label(card, text="📁 输出位置", font=("Helvetica", 11, "bold"),
                 fg=COLORS["text"], bg=COLORS["card_bg"]).pack(pady=(10, 4), padx=12, anchor=tk.W)

        self.out_info = tk.Label(
            card, text="与 PDF 同目录",
            font=("Helvetica", 10), fg=COLORS["text_secondary"], bg=COLORS["card_bg"],
        )
        self.out_info.pack(padx=12, pady=(0, 6), anchor=tk.W)

        self.out_btn = ttk.Button(
            card, text="选择文件夹", command=self._browse_output,
            style="Black.TButton",
        )
        self.out_btn.pack(padx=12, pady=(0, 10), anchor=tk.W)

    def _build_log_card(self, parent, row, col):
        """右上: 实时日志"""
        card = _card(parent, bg=COLORS["log_bg"])
        card.grid(row=row, column=col, sticky="nsew", pady=(0, 8))
        card.configure(highlightbackground="#30363d")
        card.grid_rowconfigure(1, weight=1)
        card.grid_columnconfigure(0, weight=1)

        log_title = tk.Frame(card, bg="#161b22")
        log_title.grid(row=0, column=0, sticky="ew")
        tk.Label(
            log_title, text="  📋 实时日志",
            font=("Menlo", 9), fg="#8b949e", bg="#161b22",
            anchor=tk.W,
        ).pack(fill=tk.X, ipady=2)

        self.log_text = tk.Text(
            card, wrap=tk.WORD,
            font=("Menlo", 9), bg=COLORS["log_bg"], fg=COLORS["log_fg"],
            insertbackground="white", state=tk.DISABLED,
            borderwidth=0, highlightthickness=0,
            padx=6, pady=4,
        )
        self.log_text.grid(row=1, column=0, sticky="nsew", padx=4, pady=(2, 4))

        sb = tk.Scrollbar(card, command=self.log_text.yview, bg=COLORS["log_bg"])
        sb.grid(row=1, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=sb.set)

        self.log_text.tag_configure("ts", foreground=COLORS["log_ts"])
        self.log_text.tag_configure("warn", foreground=COLORS["log_warn"])
        self.log_text.tag_configure("error", foreground=COLORS["log_error"])
        self.log_text.tag_configure("success", foreground=COLORS["log_success"])

    def _build_options(self, parent, row):
        """DPI / 语言 / 引擎 / 水印 选项行"""
        opt = tk.Frame(parent, bg=COLORS["bg"])
        opt.grid(row=row, column=0, columnspan=2, sticky="ew", pady=(0, 8))

        def _label(text):
            return tk.Label(opt, text=text, font=("Helvetica", 11),
                          fg=COLORS["text"], bg=COLORS["bg"])

        _label("DPI").pack(side=tk.LEFT, padx=(0, 4))
        self.dpi_var = tk.IntVar(value=int(self.config.get("dpi", DEFAULT_DPI)))
        ttk.Spinbox(opt, from_=72, to=300, increment=25,
                    textvariable=self.dpi_var, width=5).pack(
            side=tk.LEFT, padx=(0, 16))

        _label("语言").pack(side=tk.LEFT, padx=(0, 4))
        self.lang_var = tk.StringVar(value=self.config.get("lang", "ch"))
        ttk.Combobox(opt, textvariable=self.lang_var,
                     values=["ch", "en"], state="readonly", width=4).pack(
            side=tk.LEFT, padx=(0, 16))

        _label("引擎").pack(side=tk.LEFT, padx=(0, 4))
        self.engine_var = tk.StringVar(value=self.config.get("engine", "cv"))
        ttk.Combobox(opt, textvariable=self.engine_var,
                     values=["cv", "lama"], state="readonly", width=6).pack(
            side=tk.LEFT, padx=(0, 4))
        tk.Label(opt, text="cv=OpenCV快 / lama=深度学习高质",
                 font=("Helvetica", 9), fg=COLORS["text_secondary"], bg=COLORS["bg"],
        ).pack(side=tk.LEFT, padx=(0, 16))

        self.watermark_var = tk.BooleanVar(value=bool(self.config.get("erase_watermark", True)))
        tk.Checkbutton(opt, text="擦除右下角水印", variable=self.watermark_var,
                       font=("Helvetica", 10), fg=COLORS["text"], bg=COLORS["bg"],
                       activebackground=COLORS["bg"],
                       command=self._save_config).pack(side=tk.LEFT)

        # 选项变化即保存
        for var in (self.dpi_var, self.lang_var, self.engine_var):
            var.trace_add("write", lambda *_: self._save_config())

    def _build_progress(self, parent, row):
        """进度条行（环境警告条也挂在这里，位于进度条上方）"""
        prog = tk.Frame(parent, bg=COLORS["bg"])
        prog.grid(row=row, column=0, columnspan=2, sticky="ew", pady=(0, 8))

        self.stage_var = tk.StringVar(value="")
        tk.Label(prog, textvariable=self.stage_var, font=("Helvetica", 10),
                 fg=COLORS["text_secondary"], bg=COLORS["bg"], width=22,
                 anchor=tk.W).pack(side=tk.LEFT, padx=(0, 10))

        self.progress_bar = ttk.Progressbar(prog, mode="determinate", maximum=100)
        self.progress_bar.pack(side=tk.LEFT, fill=tk.X, expand=True)

    def _build_preview_area(self, parent, row):
        """中央: 标注/预览区 (严格16:9, 响应式)"""
        self.preview_frame = tk.Frame(
            parent, bg="#e8eaed",
            highlightbackground=COLORS["card_border"], highlightthickness=1,
        )
        self.preview_frame.grid(row=row, column=0, columnspan=2, sticky="nsew", pady=(0, 8))

        self.preview_canvas = tk.Canvas(
            self.preview_frame, bg="#e8eaed", highlightthickness=0,
        )
        self.preview_canvas.place(relx=0.5, rely=0.5, anchor=tk.CENTER)

        self.preview_frame.bind("<Configure>", self._on_preview_resize)
        self._show_preview_placeholder()

    def _show_preview_placeholder(self):
        """显示预览区占位提示"""
        self.preview_canvas.delete("all")
        w = max(100, self.preview_canvas.winfo_width())
        h = max(56, self.preview_canvas.winfo_height())
        self.preview_canvas.create_text(
            w // 2, h // 2 - 20, text="📄", anchor=tk.CENTER,
            font=("Helvetica", 36), fill="#c8cdd5",
        )
        self.preview_canvas.create_text(
            w // 2, h // 2 + 20,
            text="拖拽 PDF 开始转换\n转换完成后可在此标注漏识别区域",
            anchor=tk.CENTER, font=("Helvetica", 13), fill="#8b95a5",
            justify=tk.CENTER,
        )

    def _on_preview_resize(self, event=None):
        """响应式 16:9 计算"""
        frame_w = self.preview_frame.winfo_width()
        frame_h = self.preview_frame.winfo_height()
        if frame_w < 50 or frame_h < 50:
            return

        target_ratio = 16 / 9
        frame_ratio = frame_w / frame_h

        if frame_ratio > target_ratio:
            display_h = max(56, frame_h - 20)
            display_w = int(display_h * target_ratio)
        else:
            display_w = max(100, frame_w - 20)
            display_h = int(display_w / target_ratio)

        self.preview_canvas.place(width=display_w, height=display_h)
        self.preview_canvas.configure(width=display_w, height=display_h)

        if not self._is_annotation_mode:
            self._show_preview_placeholder()

    def _build_bottom(self, parent, row):
        """底部按钮行"""
        bottom = tk.Frame(parent, bg=COLORS["bg"])
        bottom.grid(row=row, column=0, columnspan=2, sticky="ew", pady=(4, 0))

        self.run_btn = ttk.Button(
            bottom, text="▶  开始转换", command=self._start_conversion,
            style="BlackBold.TButton",
        )
        self.run_btn.pack(side=tk.LEFT, padx=(0, 8))

        self.cancel_btn = ttk.Button(
            bottom, text="取消", command=self._cancel_conversion,
            style="Black.TButton",
        )
        self.cancel_btn.pack(side=tk.LEFT, padx=(0, 8))
        self.cancel_btn.state(["disabled"])

        self.open_btn = ttk.Button(
            bottom, text="📂  打开输出", command=self._open_output,
            style="Black.TButton",
        )
        self.open_btn.pack(side=tk.LEFT)
        self.open_btn.state(["disabled"])

        # 标注模式按钮（默认隐藏，转换完成后显示）
        self.annotate_btn = tk.Button(
            bottom, text="🖊  标注模式", command=self._enter_annotation,
            font=("Helvetica", 11),
            bg="white", fg=COLORS["accent"],
            activebackground="#f1f3f5", activeforeground=COLORS["accent"],
            relief=tk.FLAT, cursor="hand2",
            highlightbackground="#c7c7cc", highlightthickness=1,
            state=tk.DISABLED, padx=14, pady=5,
        )
        self.annotate_btn.pack(side=tk.LEFT, padx=(8, 0))
        self.annotate_btn.pack_forget()

        self.status_var = tk.StringVar(value="就绪 — 拖拽 PDF 到上方区域开始")
        tk.Label(
            bottom, textvariable=self.status_var,
            font=("Helvetica", 9), fg=COLORS["text_secondary"], bg=COLORS["bg"],
        ).pack(side=tk.RIGHT, pady=(4, 0))

    # ═══════════════════════════════════════════
    # 队列管理
    # ═══════════════════════════════════════════

    def _refresh_queue_listbox(self):
        self.queue_listbox.delete(0, tk.END)
        for i, p in enumerate(self.queue_pdfs):
            prefix = "▶ " if (self.running and i == 0) else "   "
            self.queue_listbox.insert(tk.END, f"{prefix}{p.name}")
        n = len(self.queue_pdfs)
        if n and not self.running:
            self.input_label.configure(text=f"✅  待转换 {n} 个文件", fg=COLORS["success"])

    def _clear_queue(self):
        if self.running:
            return
        self.queue_pdfs = []
        self._refresh_queue_listbox()
        self.input_label.configure(
            text="拖拽 PDF 到此处\n（支持多个文件批量转换）",
            fg=COLORS["text_secondary"])

    # ═══════════════════════════════════════════
    # 拖放事件
    # ═══════════════════════════════════════════

    def _on_drag_enter(self, event):
        self.input_drop.configure(highlightbackground=COLORS["accent"])
        self.input_label.configure(text="释放以添加文件", fg=COLORS["accent"])

    def _on_drag_leave(self, event):
        self.input_drop.configure(highlightbackground=COLORS["card_border"])
        self._refresh_queue_listbox()
        if not self.queue_pdfs:
            self.input_label.configure(
                text="拖拽 PDF 到此处\n（支持多个文件批量转换）",
                fg=COLORS["text_secondary"])

    def _on_drop(self, event):
        """处理拖放文件（支持多文件）"""
        self.input_drop.configure(highlightbackground=COLORS["card_border"])

        data = event.data.strip()
        if data.startswith("{") and data.endswith("}"):
            data = data[1:-1]

        import shlex
        raw_paths = shlex.split(data) if " " in data else data.split()
        added = 0
        for raw in raw_paths:
            p = Path(raw)
            if p.suffix.lower() == ".pdf" and p.exists():
                if p not in self.queue_pdfs:
                    self.queue_pdfs.append(p)
                    added += 1

        if added == 0:
            self.input_label.configure(text="⚠️  仅支持 .pdf 文件", fg=COLORS["danger"])
            self.root.after(2000, self._refresh_queue_listbox)
        else:
            self._refresh_queue_listbox()
            if self.output_dir is None and self.queue_pdfs:
                self._set_default_output(self.queue_pdfs[0])

    # ═══════════════════════════════════════════
    # 文件选择
    # ═══════════════════════════════════════════

    def _browse_pdf(self):
        paths = filedialog.askopenfilenames(
            title="选择 PDF 文件（可多选）",
            filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")],
        )
        added = 0
        for path in paths:
            p = Path(path)
            if p not in self.queue_pdfs:
                self.queue_pdfs.append(p)
                added += 1
        if added:
            self._refresh_queue_listbox()
            if self.output_dir is None:
                self._set_default_output(self.queue_pdfs[0])

    def _set_default_output(self, pdf: Path):
        self.output_dir = pdf.parent
        self.out_info.configure(text=f"{self.output_dir.name}", fg=COLORS["text_secondary"])
        self.status_var.set(f"输出目录: {self.output_dir}")

    def _browse_output(self):
        path = filedialog.askdirectory(title="选择输出目录")
        if path:
            self.output_dir = Path(path)
            self.out_info.configure(
                text=f"✅ {self.output_dir.name}",
                fg=COLORS["success"],
            )
            self.status_var.set(f"输出目录: {self.output_dir}")
            self._save_config()

    # ═══════════════════════════════════════════
    # 日志
    # ═══════════════════════════════════════════

    def _log(self, msg: str):
        self.log_queue.put(("msg", msg, datetime.now().strftime("%H:%M:%S")))

    def _log_warn(self, msg: str):
        self.log_queue.put(("warn", msg, datetime.now().strftime("%H:%M:%S")))

    def _log_error(self, msg: str):
        self.log_queue.put(("error", msg, datetime.now().strftime("%H:%M:%S")))

    def _log_success(self, msg: str):
        self.log_queue.put(("success", msg, datetime.now().strftime("%H:%M:%S")))

    def _poll_log(self):
        tag_map = {"warn": "warn", "error": "error", "success": "success"}
        while True:
            try:
                level, msg, ts = self.log_queue.get_nowait()
                tag = tag_map.get(level, "ts")
                self.log_text.configure(state=tk.NORMAL)
                self.log_text.insert(tk.END, f"[{ts}] ", "ts")
                self.log_text.insert(tk.END, f"{msg}\n", tag)
                self.log_text.see(tk.END)
                self.log_text.configure(state=tk.DISABLED)
            except queue.Empty:
                break
        self.root.after(100, self._poll_log)

    # ═══════════════════════════════════════════
    # 进度条
    # ═══════════════════════════════════════════

    def _set_progress(self, stage: str, current: int, total: int):
        """由子进程 PROGRESS 行驱动（线程安全，经 root.after 调度）"""
        def _apply():
            self.stage_var.set(stage)
            if total and total > 1:
                self.progress_bar.configure(mode="determinate", maximum=total, value=current)
                pct = int(current / total * 100)
                self.status_var.set(f"{stage}  {current}/{total}  ({pct}%)")
            else:
                self.progress_bar.configure(mode="indeterminate", maximum=100)
                self.progress_bar.start(12)
                self.status_var.set(f"{stage}…")
        self.root.after(0, _apply)

    def _progress_done(self):
        def _apply():
            self.progress_bar.stop()
            self.progress_bar.configure(mode="determinate", maximum=100, value=100)
        self.root.after(0, _apply)

    def _progress_reset(self):
        def _apply():
            self.progress_bar.stop()
            self.progress_bar.configure(mode="determinate", maximum=100, value=0)
            self.stage_var.set("")
        self.root.after(0, _apply)

    # ═══════════════════════════════════════════
    # 转换控制（子进程流水线）
    # ═══════════════════════════════════════════

    def _start_conversion(self):
        if not self.queue_pdfs:
            messagebox.showwarning("未选择文件",
                                   "请先拖拽 PDF 文件到输入区域，或点击选择文件")
            return
        if self.running:
            return

        missing = [p for p in self.queue_pdfs if not p.exists()]
        if missing:
            messagebox.showerror("文件不存在",
                                 f"以下文件不存在:\n" + "\n".join(str(p) for p in missing[:5]))
            return

        self.queue_total = len(self.queue_pdfs)
        self.running = True
        self.start_time = time.time()
        self.run_btn.state(["disabled"])
        self.cancel_btn.state(["!disabled"])
        self.open_btn.state(["disabled"])
        self.annotate_btn.pack_forget()
        self._save_config()

        self._log("═" * 50)
        self._log(f"批量转换 {self.queue_total} 个 PDF")
        self._log(f"DPI: {self.dpi_var.get()}  |  语言: {self.lang_var.get()}  |  "
                  f"引擎: {self.engine_var.get()}  |  水印擦除: {'开' if self.watermark_var.get() else '关'}")
        self._log("═" * 50)

        self._convert_next()

    def _convert_next(self):
        """队列：取下一个 PDF 开始转换。"""
        if not self.queue_pdfs or not self.running:
            return

        pdf = self.queue_pdfs[0]
        self.current_pdf = pdf
        self.pdf_path = pdf

        # 每个独立的 PDF 建独立存档目录
        out_base = self.output_dir or pdf.parent
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.archive_dir = out_base / f"{pdf.stem}_{timestamp}"
        self.archive_dir.mkdir(parents=True, exist_ok=True)
        self.version_counter = 0
        self._timestamp_str = timestamp

        self.last_output = self.archive_dir / f"0_{timestamp}.pptx"

        idx = self.queue_total - len(self.queue_pdfs) + 1
        self.status_var.set(f"({idx}/{self.queue_total}) {pdf.name} — 启动转换引擎…")
        self._refresh_queue_listbox()
        self._progress_reset()

        self._log(f"({idx}/{self.queue_total}) 开始: {pdf.name}")
        self._log(f"[存档] 目录: {self.archive_dir}")

        cmd = [
            sys.executable, "-u", str(PIPELINE_CV_SCRIPT),
            str(pdf), str(self.last_output),
            "--dpi", str(int(self.dpi_var.get())),
            "--lang", self.lang_var.get(),
            "--engine", self.engine_var.get(),
        ]
        if not self.watermark_var.get():
            cmd.append("--no-watermark-erase")

        env = os.environ.copy()
        env["PDF2PPTX_BUNDLE_ROOT"] = str(_BUNDLE_ROOT)
        env["PYTHONUNBUFFERED"] = "1"

        try:
            self.process = subprocess.Popen(
                cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                text=True, bufsize=1, start_new_session=True,
                cwd=str(_PROJECT_DIR), env=env,
            )
        except Exception as e:
            self._log_error(f"启动转换引擎失败: {e}")
            self._finish_current(success=False)
            return

        threading.Thread(target=self._stream_pipeline_output,
                         args=(self.process, pdf), daemon=True).start()

    def _stream_pipeline_output(self, proc: subprocess.Popen, pdf: Path):
        """读取子进程输出：日志 + PROGRESS 行解析。"""
        for line in proc.stdout:
            line = line.rstrip()
            if not line:
                continue
            if line.startswith("PROGRESS|"):
                parts = line.split("|")
                if len(parts) >= 4:
                    try:
                        self._set_progress(parts[1], int(parts[2]), int(parts[3]))
                    except ValueError:
                        pass
                continue
            self._log(line)

        proc.wait()
        success = (proc.returncode == 0 and self.last_output and self.last_output.exists())
        self.root.after(0, lambda: self._finish_current(success, proc.returncode))

    def _finish_current(self, success: bool, returncode: int | None = None):
        """单个 PDF 转换结束；若队列还有剩余则继续。"""
        self.process = None

        if success:
            self._progress_done()
            self._log_success(f"✅ 完成: {self.current_pdf.name}")
            self.version_counter = 0
            self._refresh_archive_list()
            self.annotate_btn.configure(state=tk.NORMAL)
            self.annotate_btn.pack(side=tk.LEFT, padx=(8, 0))
        else:
            self._progress_reset()
            self._log_error(f"❌ 转换失败: {self.current_pdf.name} (exit={returncode})")
            self._show_failure_help(returncode)

        self.queue_pdfs.pop(0)
        self._refresh_queue_listbox()

        if self.queue_pdfs and self.running:
            self._convert_next()
        else:
            total_t = time.time() - (self.start_time or time.time())
            self.running = False
            self.current_pdf = None
            self.run_btn.state(["!disabled"])
            self.cancel_btn.state(["disabled"])
            if success or self.last_output and self.last_output.exists():
                self.open_btn.state(["!disabled"])
            ok_count = self.queue_total - (len(self.queue_pdfs))
            if success:
                self.status_var.set(f"全部完成 — {ok_count}/{self.queue_total} 成功，耗时 {total_t:.0f}s")
                self._log_success(f"═══ 全部完成 ({ok_count}/{self.queue_total})，总耗时 {total_t:.1f}s ═══")
            else:
                self.status_var.set("转换失败，请查看日志")

    def _show_failure_help(self, returncode: int | None):
        """把常见失败翻译成可操作的提示。"""
        hints = {
            127: "转换引擎缺失 — 请确认是从完整安装包解压使用（需要 runtime/ 目录）",
            126: "转换引擎无执行权限 — 在终端运行: chmod +x runtime/bin/*",
        }
        hint = hints.get(returncode)
        if hint:
            messagebox.showwarning("转换失败", hint + "\n\n详细日志见主界面右侧日志区域。")

    def _cancel_conversion(self):
        if self.process and self.running:
            try:
                pgid = os.getpgid(self.process.pid)
                os.killpg(pgid, signal.SIGTERM)
            except (ProcessLookupError, PermissionError):
                try:
                    self.process.terminate()
                except Exception:
                    pass
            self._log_warn("⏹ 用户取消，正在终止转换引擎…")
            self.running = False

    def _on_close(self):
        if self.running:
            if not messagebox.askyesno("正在转换", "转换尚未完成，确定要退出吗？"):
                return
            self._cancel_conversion()
        try:
            self._save_config()
        except Exception:
            pass
        self.root.destroy()

    # ═══════════════════════════════════════════
    # 标注模式
    # ═══════════════════════════════════════════

    def _load_annotation_context(self, on_ready):
        """线程加载标注所需的中间产物，完成后回调。"""
        def _work():
            try:
                from pipeline_cv import render_pages, parse_layout
                import pypdfium2 as pdfium
                from PIL import Image

                # 原始页面渲染
                self._log("[标注] 渲染原始页面…")
                self._page_images = render_pages(self.pdf_path, dpi=DEFAULT_DPI)

                # 擦除底图：优先存档 clean PDF
                clean_pdf = self.archive_dir / f"0_{self._timestamp_str}.pdf" if self.archive_dir else None
                if not (clean_pdf and clean_pdf.exists()):
                    clean_pdf = self.last_output.with_suffix(".pdf") if self.last_output else None

                self._clean_images = []
                if clean_pdf and clean_pdf.exists():
                    self._log(f"[标注] 加载擦除底图: {clean_pdf.name}")
                    doc = pdfium.PdfDocument(str(clean_pdf))
                    for i in range(len(doc)):
                        bitmap = doc[i].render(scale=DEFAULT_DPI / 72)
                        self._clean_images.append(bitmap.to_pil().convert("RGB"))
                    doc.close()

                if not self._clean_images:
                    self._clean_images = self._page_images

                # 版面数据：从 MinerU 输出解析
                self._log("[标注] 解析版面数据…")
                middle_json = None
                for base in (Path("/tmp/pdf2pptx_work/mineru_output"),):
                    if base.exists():
                        cands = sorted(base.rglob(f"{self.pdf_path.stem}_middle.json"))
                        if cands:
                            middle_json = cands[0]
                if middle_json:
                    self._layout_pages = parse_layout(middle_json)
                else:
                    self._layout_pages = [
                        {"page_idx": i, "page_size": [img.width * 72 / DEFAULT_DPI,
                                                      img.height * 72 / DEFAULT_DPI],
                         "text_blocks": []}
                        for i, img in enumerate(self._page_images)
                    ]
                    self._log_warn("[标注] 未找到版面数据，将按空白版面处理")

                self.root.after(0, on_ready)
            except Exception as e:
                import traceback
                self._log_error(f"[标注] 加载失败: {e}")
                self.root.after(0, lambda: messagebox.showerror(
                    "标注加载失败", f"无法准备标注环境:\n{e}"))

        threading.Thread(target=_work, daemon=True).start()

    def _enter_annotation(self):
        """进入标注模式：先异步准备底图，再嵌入 AnnotationPanel。"""
        if not self.pdf_path:
            messagebox.showwarning("无法标注", "请先完成 PDF 转换")
            return

        self._is_annotation_mode = True
        self.preview_canvas.delete("all")
        self.preview_canvas.create_text(
            self.preview_canvas.winfo_width() // 2,
            max(40, self.preview_canvas.winfo_height() // 2),
            text="正在准备标注环境…", anchor=tk.CENTER,
            font=("Helvetica", 13), fill="#8b95a5",
        )
        self.status_var.set("正在准备标注环境…")
        self.annotate_btn.configure(state=tk.DISABLED)

        self._load_annotation_context(self._mount_annotation_panel)

    def _mount_annotation_panel(self):
        from annotation_ui import AnnotationPanel

        output_name = (f"{self.version_counter + 1}_{self._timestamp_str}.pptx"
                       if self._timestamp_str else "annotated.pptx")
        self.annotation_panel = AnnotationPanel(
            self.preview_frame,
            images=self._clean_images,
            output_name=output_name,
            on_back=self._exit_annotation,
            on_recognize=self._run_annotation_recognition,
        )
        self.annotation_panel.place(x=0, y=0, relwidth=1, relheight=1)
        self.status_var.set("标注模式 — 在漏识别文字区域拖拽画框")
        self._log("🖊 进入标注模式 — 在漏识别文字区域拖拽画框")

    def _exit_annotation(self):
        """退出标注模式，恢复预览区占位状态。"""
        self._is_annotation_mode = False
        if self.annotation_panel:
            self.annotation_panel.destroy()
            self.annotation_panel = None

        self._show_preview_placeholder()
        self._on_preview_resize()
        self.annotate_btn.configure(state=tk.NORMAL)
        self._log("返回转换界面")

    def _run_annotation_recognition(self, manual_boxes: list):
        """在线程中运行标注识别。"""
        self._log("═" * 50)
        self._log(f"🔍 开始识别 {len(manual_boxes)} 个标注框...")

        self.version_counter += 1
        annotated_path = self.archive_dir / f"{self.version_counter}_{self._timestamp_str}.pptx"

        self._log(f"输出: {annotated_path.name} (v{self.version_counter})")
        self.status_var.set("识别标注中...")
        self._progress_reset()
        self._set_progress("MinerU 分析标注", 0, 1)

        t = threading.Thread(
            target=self._do_annotation_recognition,
            args=(manual_boxes, annotated_path),
            daemon=True,
        )
        t.start()

    def _do_annotation_recognition(self, manual_boxes: list, output_path: Path):
        """标注识别：调用 pipeline_cv.annotate_and_rebuild()。"""
        try:
            from pipeline_cv import annotate_and_rebuild

            output_pptx, final_images = annotate_and_rebuild(
                page_images=self._page_images,
                clean_images=self._clean_images,
                layout_pages=self._layout_pages,
                manual_boxes=manual_boxes,
                output_pptx=output_path,
                engine=self.engine_var.get(),
            )

            self._clean_images = final_images
            self.last_output = output_pptx
            self._log_success("✅ 标注识别完成！")
            self._log(f"输出: {output_pptx}")
            self._progress_done()
            self.root.after(0, lambda: self.status_var.set(
                f"标注识别完成 — {output_pptx.name}"))
            self.root.after(0, self._refresh_archive_list)

            if self.annotation_panel:
                self.root.after(0, lambda: self.annotation_panel.on_recognition_done(True))

        except Exception as e:
            import traceback
            tb = traceback.format_exc()
            self._log_error(f"❌ 标注识别失败: {e}")
            self._log_error(tb)
            self._progress_reset()
            if self.annotation_panel:
                self.root.after(0, lambda: self.annotation_panel.on_recognition_done(False))

    # ═══════════════════════════════════════════
    # 存档/版本管理
    # ═══════════════════════════════════════════

    def _refresh_archive_list(self):
        """扫描存档目录，更新下拉框（只列出版本 PDF）。"""
        if not self.archive_dir or not self.archive_dir.exists():
            if hasattr(self, 'archive_combo'):
                self.archive_combo.set("暂无存档")
                self.archive_combo.configure(state="disabled")
                self.load_archive_btn.state(["disabled"])
            return

        pdf_files = sorted(
            [f.name for f in self.archive_dir.glob("*.pdf")
             if f.stem.split("_")[0].isdigit()],
            key=lambda x: int(x.split("_")[0])
        )
        if not pdf_files:
            if hasattr(self, 'archive_combo'):
                self.archive_combo.set("暂无存档")
                self.archive_combo.configure(state="disabled")
                self.load_archive_btn.state(["disabled"])
        else:
            if hasattr(self, 'archive_combo'):
                self.archive_combo.configure(values=pdf_files, state="readonly")
                self.archive_combo.set(pdf_files[-1])
                self.load_archive_btn.state(["!disabled"])

    def _load_archive_for_annotation(self):
        """加载选中版本的 PDF 进入标注模式。"""
        if not self.archive_dir or not self.archive_dir.exists():
            return
        selected = self.archive_combo.get()
        if not selected or selected == "暂无存档":
            return

        pdf_path = self.archive_dir / selected
        if not pdf_path.exists():
            messagebox.showerror("文件不存在", f"找不到文件: {pdf_path}")
            return

        pptx_name = selected.replace(".pdf", ".pptx")
        pptx_path = self.archive_dir / pptx_name
        if not pptx_path.exists():
            messagebox.showwarning("找不到 PPTX",
                f"找不到对应 PPTX: {pptx_path.name}\n\n"
                "请确认该版本的 PPTX 文件存在于存档目录中。")
            return

        self.last_output = pptx_path

        try:
            import pypdfium2 as pdfium
            doc = pdfium.PdfDocument(str(pdf_path))
            self._clean_images = []
            for i in range(len(doc)):
                bitmap = doc[i].render(scale=DEFAULT_DPI / 72)
                self._clean_images.append(bitmap.to_pil().convert("RGB"))
            doc.close()
            self._page_images = self._clean_images
            self._layout_pages = [
                {"page_idx": i, "page_size": [img.width * 72 / DEFAULT_DPI,
                                              img.height * 72 / DEFAULT_DPI],
                 "text_blocks": []}
                for i, img in enumerate(self._clean_images)
            ]
            self._log(f"[存档] 加载 PDF: {selected} ({len(self._clean_images)} 页)")
            self._is_annotation_mode = True
            self.preview_canvas.delete("all")
            self._mount_annotation_panel()
        except Exception as e:
            messagebox.showerror("加载失败", f"无法渲染 PDF 页面: {e}")

    def _toggle_zoom(self, event=None):
        """ESC 切换全屏/还原（macOS 兼容）"""
        is_full = self.root.attributes("-fullscreen")
        self.root.attributes("-fullscreen", not is_full)

    def _open_output(self):
        if self.last_output and self.last_output.exists():
            subprocess.run(["open", "-R", str(self.last_output)])
        else:
            messagebox.showinfo("文件不存在", "输出文件不存在或已被删除")

    def run(self):
        self.root.update_idletasks()
        self.root.lift()
        self.root.focus_force()
        self.root.mainloop()


if __name__ == "__main__":
    PDF2PPTXApp().run()
