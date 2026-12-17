"""
IOPaint LaMa 轻量加载器 — 绕过 __init__.py 的全量模型导入，只加载 LaMa 所需模块。
用法:
    from lama_loader import LaMaInpainter
    eraser = LaMaInpainter(device="cpu")
    result = eraser.erase(image, mask)
"""

# Copyright (c) 2026 Doral · Apache-2.0 · github.com/Doral2026/Doral-pdf-to-pptx
__author__ = "Doral"

import sys
import os
import importlib.util
from types import ModuleType

_PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
_BUNDLE_ROOT = os.environ.get("PDF2PPTX_BUNDLE_ROOT") or os.path.dirname(_PROJECT_DIR)
# LaMa 权重定位：app/models/ / 便携包根目录 models/ / 应用数据目录（bootstrap 下载）
_APP_DATA = os.path.join(os.path.expanduser("~"), "Library", "Application Support", "PDF转PPTX")
_LAMA_MODEL_CANDIDATES = [
    os.path.join(_PROJECT_DIR, "models", "big-lama.pt"),
    os.path.join(_BUNDLE_ROOT, "models", "big-lama.pt"),
    os.path.join(_APP_DATA, "models", "big-lama.pt"),
]
_LOCAL_LAMA_MODEL = next((p for p in _LAMA_MODEL_CANDIDATES if os.path.exists(p)), _LAMA_MODEL_CANDIDATES[0])

# ─── 自动定位 IOPaint 源码目录（便携包内 / 原开发目录均可） ───
_IOPAINT_CANDIDATES = [
    os.path.join(_PROJECT_DIR, "iopaint"),
    os.path.join(_BUNDLE_ROOT, "app", "iopaint"),
    os.path.join(_PROJECT_DIR, "IOPaint-main"),
    os.path.join(_BUNDLE_ROOT, "IOPaint-main"),
    "/Volumes/macwork/pdf转ppt/IOPaint-main",
]


def _find_iopaint_root() -> str:
    for c in _IOPAINT_CANDIDATES:
        if os.path.exists(os.path.join(c, "iopaint", "model", "lama.py")):
            return c
    return _IOPAINT_CANDIDATES[-1]


_IOPAINT_ROOT = _find_iopaint_root()

# 设置 LAMA_MODEL_URL 指向本地模型，避免从 GitHub 下载
if os.path.exists(_LOCAL_LAMA_MODEL):
    os.environ.setdefault("LAMA_MODEL_URL", _LOCAL_LAMA_MODEL)

# ─── 构建 iopaint 包命名空间（阻止 __init__.py 触发全量导入） ───

def _ensure_iopaint_package():
    """创建 iopaint 和子包的命名空间，防止 __init__.py 自动执行。"""
    def make_pkg(name):
        if name not in sys.modules:
            m = ModuleType(name)
            m.__path__ = []
            m.__package__ = name
            sys.modules[name] = m
        return sys.modules[name]

    make_pkg("iopaint")
    make_pkg("iopaint.model")
    make_pkg("iopaint.model.anytext")
    make_pkg("iopaint.model.anytext.utils")

    # 设置 iopaint.model 的 __path__ 以允许子模块导入
    sys.modules["iopaint.model"].__path__ = [
        os.path.join(_IOPAINT_ROOT, "iopaint", "model")
    ]


def _load_module_stealth(name, filepath):
    """绕过包 __init__.py 直接加载子模块。"""
    spec = importlib.util.spec_from_file_location(name, filepath)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


class LaMaInpainter:
    """LaMa 文字擦除器封装。"""

    def __init__(self, device="cpu"):
        _ensure_iopaint_package()

        # Mock diffusers（LaMa 不需要扩散模型，但 base.py → utils.py 导入它）
        if "diffusers" not in sys.modules:
            _diffusers = ModuleType("diffusers")
            for _name in (
                "DDIMScheduler", "PNDMScheduler", "LMSDiscreteScheduler",
                "EulerDiscreteScheduler", "EulerAncestralDiscreteScheduler",
                "DPMSolverMultistepScheduler", "UniPCMultistepScheduler",
                "LCMScheduler", "DPMSolverSinglestepScheduler",
                "KDPM2DiscreteScheduler", "KDPM2AncestralDiscreteScheduler",
                "HeunDiscreteScheduler",
            ):
                setattr(_diffusers, _name, type(_name, (), {}))
            sys.modules["diffusers"] = _diffusers

        # 加载依赖链（按拓扑顺序）
        _load_module_stealth("iopaint.const",
            os.path.join(_IOPAINT_ROOT, "iopaint", "const.py"))
        _load_module_stealth("iopaint.helper",
            os.path.join(_IOPAINT_ROOT, "iopaint", "helper.py"))
        _load_module_stealth("iopaint.schema",
            os.path.join(_IOPAINT_ROOT, "iopaint", "schema.py"))
        _load_module_stealth("iopaint.model.base",
            os.path.join(_IOPAINT_ROOT, "iopaint", "model", "base.py"))
        _load_module_stealth("iopaint.model.lama",
            os.path.join(_IOPAINT_ROOT, "iopaint", "model", "lama.py"))

        import torch
        self.device = torch.device(device)
        self._model = None

    @property
    def model(self):
        if self._model is None:
            from iopaint.model.lama import LaMa
            self._model = LaMa(device=self.device)
        return self._model

    def erase(self, image, mask):
        """
        image: np.ndarray (H, W, 3) RGB uint8
        mask:  np.ndarray (H, W) uint8 — 255=擦除区域, 0=保留区域
        returns: np.ndarray (H, W, 3) BGR uint8
        """
        from iopaint.schema import InpaintRequest
        from iopaint.helper import pad_img_to_modulo

        h, w = image.shape[:2]
        config = InpaintRequest()

        # LaMa 要求尺寸整除 8，padding 后推理再裁回
        pad_image = pad_img_to_modulo(image, mod=8)
        pad_mask = pad_img_to_modulo(mask, mod=8)

        result = self.model.forward(pad_image, pad_mask, config)

        # 裁回原始尺寸
        if result.shape[0] != h or result.shape[1] != w:
            result = result[:h, :w, :]
        return result

    def erase_from_bboxes(self, image, bboxes):
        """
        从 bbox 列表生成 mask 并擦除。
        bboxes: list of [x0, y0, x1, y1] (像素坐标, int)
        """
        import numpy as np
        mask = np.zeros(image.shape[:2], dtype=np.uint8)
        for bbox in bboxes:
            x0, y0, x1, y1 = [int(v) for v in bbox]
            mask[y0:y1, x0:x1] = 255
        return self.erase(image, mask)
