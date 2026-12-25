# -*- coding: utf-8 -*-

import logging
import math
import multiprocessing
import os
import re
import subprocess
import sys
import shutil
import threading
import time
import uuid
import warnings
from concurrent.futures import ProcessPoolExecutor, as_completed
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from safe_output import publish_output


try:
    import bridge
except ImportError:
    class _DummyBridge:
        def expose(self, func):
            return func

        def update_terminal(self, msg: str):
            return None

    bridge = _DummyBridge()


def push_heartbeat_log(msg: str) -> None:
    try:
        if getattr(bridge, "update_terminal", None):
            bridge.update_terminal(msg)
    except Exception:
        pass


# ---------------------------------------------------------
# 运行环境准备
# ---------------------------------------------------------
def _get_base_dirs() -> List[Path]:
    """兼容源码运行、PyInstaller onedir、PyInstaller onefile。"""
    dirs: List[Path] = []

    if getattr(sys, "frozen", False):
        dirs.append(Path(sys.executable).parent)
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            dirs.append(Path(meipass))
    else:
        dirs.append(Path(__file__).parent)

    dirs.append(Path.cwd())

    unique: List[Path] = []
    seen = set()
    for d in dirs:
        try:
            key = str(d.resolve())
        except Exception:
            key = str(d)
        if key not in seen:
            seen.add(key)
            unique.append(d)
    return unique


BASE_DIRS = _get_base_dirs()
BASE_DIR = BASE_DIRS[0]


def _prepend_env_path(path_obj: Path) -> None:
    if not path_obj or not path_obj.exists():
        return

    path_str = str(path_obj)
    current = os.environ.get("PATH", "")
    parts = current.split(os.pathsep) if current else []
    if path_str and path_str not in parts:
        os.environ["PATH"] = path_str + (os.pathsep + current if current else "")


def _find_existing_dir(candidates: List[Path]) -> Path:
    for p in candidates:
        if p.exists() and p.is_dir():
            return p
    return candidates[0]


def _find_tesseract_dir() -> Path:
    candidates: List[Path] = []
    for base in BASE_DIRS:
        candidates.extend([
            base / "runtime" / "Tesseract",
            base / "runtime" / "Tesseract" / "bin",
            base / "Tesseract",
            base / "Tesseract" / "bin",
        ])

    exe_names = ["tesseract.exe", "tesseract"]
    for p in candidates:
        if p.exists() and p.is_dir():
            if any((p / exe).exists() for exe in exe_names):
                return p

    return candidates[0]


def _find_tessdata_dir(tess_dir: Path) -> Path:
    candidates: List[Path] = []
    for base in BASE_DIRS:
        candidates.extend([
            base / "runtime" / "Tesseract" / "tessdata",
            base / "runtime" / "Tesseract" / "share" / "tessdata",
            base / "runtime" / "tessdata",
            base / "Tesseract" / "tessdata",
            base / "Tesseract" / "share" / "tessdata",
        ])

    candidates.extend([
        tess_dir / "tessdata",
        tess_dir.parent / "tessdata",
        tess_dir / "share" / "tessdata",
        tess_dir.parent / "share" / "tessdata",
    ])

    for p in candidates:
        if p.exists() and p.is_dir():
            if (p / "chi_sim.traineddata").exists() or (p / "eng.traineddata").exists():
                return p

    for base in BASE_DIRS:
        for root in [base / "runtime" / "Tesseract", base / "runtime", base / "Tesseract"]:
            if not root.exists() or not root.is_dir():
                continue
            try:
                for p in root.rglob("tessdata"):
                    if p.is_dir() and (
                        (p / "chi_sim.traineddata").exists() or (p / "eng.traineddata").exists()
                    ):
                        return p
            except Exception:
                pass

    return candidates[0]


def _is_ascii_path(path_obj: Path) -> bool:
    try:
        str(path_obj).encode("ascii")
        return True
    except UnicodeEncodeError:
        return False


def _public_ascii_tessdata_cache() -> Path:
    return Path(r"C:\Users\Public\QuanQuanTreasureBox\tessdata")


def _copy_tessdata_tree(src: Path, dst: Path) -> bool:
    try:
        if not src.exists() or not src.is_dir():
            return False
        dst.mkdir(parents=True, exist_ok=True)

        for item in src.iterdir():
            target = dst / item.name
            if item.is_dir():
                shutil.copytree(item, target, dirs_exist_ok=True)
            elif item.is_file():
                if (not target.exists()) or item.stat().st_mtime > target.stat().st_mtime or item.stat().st_size != target.stat().st_size:
                    shutil.copy2(item, target)
        return (dst / "chi_sim.traineddata").exists() and (dst / "eng.traineddata").exists()
    except Exception:
        return False


def _prepare_tessdata_for_tesseract(src: Path) -> Path:
    if sys.platform == "win32" and src.exists() and src.is_dir():
        cache = _public_ascii_tessdata_cache()
        if _copy_tessdata_tree(src, cache):
            return cache
    return src


TESS_DIR = _find_tesseract_dir()
TESSDATA_SOURCE_DIR = _find_tessdata_dir(TESS_DIR)
TESSDATA_DIR = TESSDATA_SOURCE_DIR
_TESSDATA_SYNCED = False
_TESSDATA_LOCK = threading.Lock()
_TESSERACT_GLOBAL_LOCK = threading.Lock()
GS_BIN_DIR = _find_existing_dir([base / "Ghostscript" / "bin" for base in BASE_DIRS])

_prepend_env_path(TESS_DIR)
_prepend_env_path(TESS_DIR / "bin")
_prepend_env_path(GS_BIN_DIR)


def _ensure_tessdata_ready() -> Path:
    global TESSDATA_DIR, _TESSDATA_SYNCED
    with _TESSDATA_LOCK:
        if TESSDATA_DIR != TESSDATA_SOURCE_DIR:
            if TESSDATA_DIR.exists() and TESSDATA_DIR.is_dir():
                os.environ["TESSDATA_PREFIX"] = str(TESSDATA_DIR)
            return TESSDATA_DIR
        if not _TESSDATA_SYNCED:
            if not _is_ascii_path(TESSDATA_SOURCE_DIR):
                TESSDATA_DIR = _prepare_tessdata_for_tesseract(TESSDATA_SOURCE_DIR)
            _TESSDATA_SYNCED = True
        if TESSDATA_DIR.exists() and TESSDATA_DIR.is_dir():
            os.environ["TESSDATA_PREFIX"] = str(TESSDATA_DIR)
        else:
            os.environ.pop("TESSDATA_PREFIX", None)
        return TESSDATA_DIR


if TESSDATA_DIR.exists() and TESSDATA_DIR.is_dir():
    os.environ["TESSDATA_PREFIX"] = str(TESSDATA_DIR)
else:
    os.environ.pop("TESSDATA_PREFIX", None)

try:
    import ocrmypdf
except Exception:
    ocrmypdf = None

logging.getLogger("ocrmypdf").setLevel(logging.ERROR)
warnings.filterwarnings("ignore", module=r"^(ocrmypdf|pdfminer|PIL)")


# ---------------------------------------------------------
# RapidOCR AI 引擎（优先 rapidocr v3 PP-OCRv5/v6，兼容 rapidocr_onnxruntime PP-OCRv4）
# 支持外置高精度 Server 模型目录 runtime/rapidocr_models/、按需关闭 cls、多进程并发
# ---------------------------------------------------------
_RAPIDOCR_CACHE: Dict[Tuple[bool, int], Any] = {}
_RAPIDOCR_LOCK = threading.Lock()
_RAPIDOCR_MAX_LONG_EDGE = 4200
_MIN_CONFIDENCE = 0.35
_VALID_ENGINES = {"rapidocr", "tesseract"}
_VALID_ENHANCE_MODES = {"auto", "blur", "fast"}


def _find_custom_rapidocr_models() -> Tuple[Optional[Path], Optional[Path], Optional[Path], Optional[Path]]:
    """探测用户放入 runtime/rapidocr_models/ 的外置高精度 Server/自定义 ONNX 模型及可选字典。"""
    for base in BASE_DIRS:
        model_dir = base / "runtime" / "rapidocr_models"
        if not model_dir.is_dir():
            continue
        onnx_files = sorted(model_dir.glob("*.onnx"), key=lambda p: p.name.lower())
        det = next((p for p in onnx_files if "det" in p.name.lower()), None)
        rec = next((p for p in onnx_files if "rec" in p.name.lower()), None)
        cls = next((p for p in onnx_files if "cls" in p.name.lower()), None)
        keys = next((p for p in sorted(model_dir.glob("*.txt"), key=lambda p: p.name.lower())), None)
        if det and rec:
            return det, rec, cls, keys
    return None, None, None, None


class _RapidOCRAdapter:
    """
    统一封装 rapidocr v3 (PP-OCRv5/v6) 与 rapidocr_onnxruntime (PP-OCRv4)，
    始终返回标准三元组列表 ([[box, text, score], ...], elapse) 以保持全仓库接口一致。
    """

    def __init__(self, use_cls: bool = False, intra_threads: int = -1) -> None:
        self.use_cls = bool(use_cls)
        self.intra_threads = int(intra_threads)
        self.backend_label = "RapidOCR"
        self._is_v3 = False
        self._engine = self._init_engine()

    def _init_engine(self):
        custom_det, custom_rec, custom_cls, custom_keys = _find_custom_rapidocr_models()

        # 优先使用 rapidocr v3（显式绑定本地离线 ONNX 路径 + 预加载校验，零联网下载）
        try:
            import rapidocr as _rpkg
            from rapidocr import RapidOCR as RapidOCRV3

            models_dir = Path(_rpkg.__file__).resolve().parent / "models"
            default_cls = models_dir / "ch_ppocr_mobile_v2.0_cls_mobile.onnx"
            params: Dict[str, Any] = {
                "Global.use_cls": self.use_cls,
                "Global.max_side_len": _RAPIDOCR_MAX_LONG_EDGE,
                "Global.text_score": _MIN_CONFIDENCE,
                "Global.log_level": "error",
            }
            if self.intra_threads > 0:
                params["EngineConfig.onnxruntime.intra_op_num_threads"] = self.intra_threads
                params["EngineConfig.onnxruntime.inter_op_num_threads"] = 1

            cls_path: Optional[Path] = custom_cls if (custom_cls and custom_cls.is_file()) else (default_cls if default_cls.is_file() else None)

            if custom_det and custom_rec:
                params["Det.model_path"] = str(custom_det)
                params["Rec.model_path"] = str(custom_rec)
                if custom_keys and custom_keys.is_file():
                    params["Rec.rec_keys_path"] = str(custom_keys)
                self.backend_label = "RapidOCR 外置高精度模型"
            else:
                v6_det = models_dir / "PP-OCRv6_det_small.onnx"
                v6_rec = models_dir / "PP-OCRv6_rec_small.onnx"
                v5_det = models_dir / "ch_PP-OCRv5_det_mobile.onnx"
                v5_rec = models_dir / "ch_PP-OCRv5_rec_mobile.onnx"
                if v6_det.is_file() and v6_rec.is_file():
                    params["Det.model_path"] = str(v6_det)
                    params["Rec.model_path"] = str(v6_rec)
                    self.backend_label = "RapidOCR PP-OCRv6"
                elif v5_det.is_file() and v5_rec.is_file():
                    from rapidocr import OCRVersion, ModelType
                    params["Det.ocr_version"] = OCRVersion.PPOCRV5
                    params["Rec.ocr_version"] = OCRVersion.PPOCRV5
                    params["Det.model_type"] = ModelType.MOBILE
                    params["Rec.model_type"] = ModelType.MOBILE
                    params["Det.model_path"] = str(v5_det)
                    params["Rec.model_path"] = str(v5_rec)
                    self.backend_label = "RapidOCR PP-OCRv5"
                else:
                    raise FileNotFoundError(f"rapidocr v3 本地离线模型缺失: {models_dir}")

            if self.use_cls:
                if cls_path is None:
                    raise FileNotFoundError(f"rapidocr v3 本地方向分类模型缺失: {default_cls}")
                params["Cls.model_path"] = str(cls_path)

            engine = RapidOCRV3(params=params)
            # 强制在初始化阶段即完成 det/rec/cls ONNX 会话加载，避免延迟初始化掩盖损坏或缺失模型
            if hasattr(engine, "_load_det_model"):
                engine._load_det_model()
            if hasattr(engine, "_load_rec_model"):
                engine._load_rec_model()
            if self.use_cls and hasattr(engine, "_load_cls_model"):
                engine._load_cls_model()

            self._is_v3 = True
            return engine
        except Exception as v3_err:
            logging.getLogger("core_ocr").info("rapidocr v3 unavailable, falling back to rapidocr_onnxruntime: %s", v3_err)

        # 回退至 rapidocr_onnxruntime (PP-OCRv4)
        from rapidocr_onnxruntime import RapidOCR as RapidOCRLegacy

        kwargs: Dict[str, Any] = {
            "use_cls": self.use_cls,
            "max_side_len": _RAPIDOCR_MAX_LONG_EDGE,
            "text_score": _MIN_CONFIDENCE,
        }
        if self.intra_threads > 0:
            kwargs["intra_op_num_threads"] = self.intra_threads
            kwargs["inter_op_num_threads"] = 1
        if custom_det and custom_rec:
            kwargs["det_model_path"] = str(custom_det)
            kwargs["rec_model_path"] = str(custom_rec)
            if custom_cls and custom_cls.is_file():
                kwargs["cls_model_path"] = str(custom_cls)
            if custom_keys and custom_keys.is_file():
                kwargs["rec_keys_path"] = str(custom_keys)
            self.backend_label = "RapidOCR 外置模型"
        else:
            self.backend_label = "RapidOCR PP-OCRv4"
        self._is_v3 = False
        return RapidOCRLegacy(**kwargs)

    def __call__(self, img) -> Tuple[List[Any], Any]:
        if self._is_v3:
            out = self._engine(img)
            items: List[Any] = []
            if out is not None and getattr(out, "boxes", None) is not None and getattr(out, "txts", None) is not None:
                boxes = out.boxes
                txts = out.txts
                scores = getattr(out, "scores", None)
                if scores is None:
                    scores = [0.95] * len(txts)
                for box, txt, score in zip(boxes, txts, scores):
                    box_list = box.tolist() if hasattr(box, "tolist") else box
                    items.append([box_list, str(txt), float(score)])
            return items, getattr(out, "elapse", None)
        res, elapse = self._engine(img)
        return list(res or []), elapse


def _get_rapidocr_engine(use_cls: bool = False, intra_threads: int = -1):
    """延迟加载 RapidOCR (PP-OCRv6/v5/v4 ONNX) 并确认 OpenCV/PyMuPDF/NumPy 就绪。"""
    key = (bool(use_cls), int(intra_threads))
    if key in _RAPIDOCR_CACHE:
        return _RAPIDOCR_CACHE[key]
    with _RAPIDOCR_LOCK:
        if key in _RAPIDOCR_CACHE:
            return _RAPIDOCR_CACHE[key]
        try:
            import cv2  # noqa: F401
            import fitz  # noqa: F401
            import numpy  # noqa: F401
            adapter = _RapidOCRAdapter(use_cls=use_cls, intra_threads=intra_threads)
            _RAPIDOCR_CACHE[key] = adapter
            return adapter
        except Exception as exc:
            logging.getLogger("core_ocr").warning("RapidOCR init failed: %s", exc)
            return None


def get_shared_rapidocr_engine(use_cls: bool = False, intra_threads: int = -1):
    """供 core_ocr_extract / core_invoice 等模块复用的统一 AI OCR 引擎入口。"""
    return _get_rapidocr_engine(use_cls=use_cls, intra_threads=intra_threads)


def _measure_image_quality(bgr_img) -> Tuple[float, float]:
    """评估图像锐度（拉普拉斯方差）与局部对比度（灰度标准差）。"""
    import cv2

    gray = cv2.cvtColor(bgr_img, cv2.COLOR_BGR2GRAY)
    sharpness = float(cv2.Laplacian(gray, cv2.CV_64F).var())
    contrast = float(gray.std())
    return sharpness, contrast


def _deskew_bgr_image(bgr_img):
    """
    使用 OpenCV 检测轻度倾斜扫描件（0.5° ~ 12°）并自动扶正，
    返回 (deskewed_bgr, inv_matrix, angle_deg)。
    若倾斜极小或不可靠则返回原图与 None 逆矩阵，避免误旋导致版面失真。
    """
    import cv2
    import numpy as np

    h, w = bgr_img.shape[:2]
    if h < 80 or w < 80:
        return bgr_img, None, 0.0

    gray = cv2.cvtColor(bgr_img, cv2.COLOR_BGR2GRAY)
    # 降采样加快角度估算
    scale = min(1.0, 1000.0 / float(max(h, w)))
    small = cv2.resize(gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA) if scale < 1.0 else gray
    _, bw = cv2.threshold(small, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)

    # 水平形态学膨胀把同行文字连成长条，利用最小外接矩形角度估算行倾角
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (25, 3))
    dilated = cv2.dilate(bw, kernel, iterations=1)
    contours, _ = cv2.findContours(dilated, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    angles: List[float] = []
    weights: List[float] = []
    for cnt in contours:
        if len(cnt) < 5:
            continue
        (_, _), (rw, rh), ang = cv2.minAreaRect(cnt)
        long_side = max(rw, rh)
        short_side = max(1.0, min(rw, rh))
        if long_side < 40 or (long_side / short_side) < 2.5:
            continue
        if rw < rh:
            ang = ang - 90.0
        while ang > 45.0:
            ang -= 90.0
        while ang <= -45.0:
            ang += 90.0
        if abs(ang) <= 12.0:
            angles.append(float(ang))
            weights.append(float(long_side))

    if len(angles) < 2:
        return bgr_img, None, 0.0

    # 加权中位数抗离群干扰
    order = np.argsort(angles)
    sorted_a = np.array(angles)[order]
    sorted_w = np.array(weights)[order]
    cum = np.cumsum(sorted_w)
    median_angle = float(sorted_a[np.searchsorted(cum, cum[-1] * 0.5)])

    if not (0.5 <= abs(median_angle) <= 12.0):
        return bgr_img, None, 0.0

    center = (w / 2.0, h / 2.0)
    rot_mat = cv2.getRotationMatrix2D(center, median_angle, 1.0)
    inv_mat = cv2.getRotationMatrix2D(center, -median_angle, 1.0)
    deskewed = cv2.warpAffine(
        bgr_img,
        rot_mat,
        (w, h),
        flags=cv2.INTER_CUBIC,
        borderMode=cv2.BORDER_CONSTANT,
        borderValue=(255, 255, 255),
    )
    return deskewed, inv_mat, median_angle


def _map_boxes_affine(items: List[Any], inv_mat, orig_size: Tuple[int, int], work_size: Tuple[int, int]) -> List[Any]:
    """将纠偏后图像上识别出的坐标逆变换回原图坐标系，保证无损透明文本层精准对齐原页面。"""
    if inv_mat is None or not items:
        return items
    orig_w, orig_h = orig_size
    work_w, work_h = work_size
    if work_w <= 0 or work_h <= 0:
        return items
    sx = float(orig_w) / float(work_w)
    sy = float(orig_h) / float(work_h)
    mapped: List[Any] = []
    for item in items:
        if not item or len(item) < 3:
            continue
        box, txt, score = item[0], item[1], item[2]
        new_box = []
        for pt in box:
            px = float(pt[0]) * sx
            py = float(pt[1]) * sy
            ox = float(inv_mat[0, 0] * px + inv_mat[0, 1] * py + inv_mat[0, 2])
            oy = float(inv_mat[1, 0] * px + inv_mat[1, 1] * py + inv_mat[1, 2])
            ox = max(0.0, min(float(orig_w), ox))
            oy = max(0.0, min(float(orig_h), oy))
            new_box.append([ox, oy])
        mapped.append([new_box, txt, score])
    return mapped


def _enhance_blurry_image(bgr_img, upscale: bool = True):
    """
    针对模糊、低对比度、发灰或二次复印的中文扫描件进行图像增强：
    可选双三次轻度超分 -> 保边双边去噪 -> CLAHE 自适应局部对比度拉伸 -> 非锐化掩模锐化笔画。
    返回 (enhanced_bgr, scale_factor)。
    """
    import cv2

    h, w = bgr_img.shape[:2]
    scale = 1.0
    work = bgr_img
    if upscale and max(h, w) < 2800:
        scale = min(1.5, _RAPIDOCR_MAX_LONG_EDGE / max(1, max(h, w)))
        if scale > 1.05:
            work = cv2.resize(
                bgr_img,
                None,
                fx=scale,
                fy=scale,
                interpolation=cv2.INTER_CUBIC,
            )
        else:
            scale = 1.0

    gray = cv2.cvtColor(work, cv2.COLOR_BGR2GRAY)
    denoised = cv2.bilateralFilter(gray, d=5, sigmaColor=35, sigmaSpace=35)
    clahe = cv2.createCLAHE(clipLimit=2.4, tileGridSize=(8, 8))
    contrasted = clahe.apply(denoised)
    blurred = cv2.GaussianBlur(contrasted, (0, 0), 1.4)
    sharpened = cv2.addWeighted(contrasted, 1.65, blurred, -0.65, 0)
    enhanced_bgr = cv2.cvtColor(sharpened, cv2.COLOR_GRAY2BGR)
    return enhanced_bgr, scale


def _score_ocr_items(items: Optional[List[Any]]) -> Tuple[float, float, int]:
    """计算一次识别结果的加权得分、平均置信度与有效字符数。"""
    if not items:
        return 0.0, 0.0, 0
    total_chars = 0
    weighted = 0.0
    conf_sum = 0.0
    valid_lines = 0
    for item in items:
        if not item or len(item) < 3:
            continue
        text = str(item[1] or "").strip()
        try:
            conf = float(item[2])
        except Exception:
            conf = 0.0
        if not text or not (conf >= _MIN_CONFIDENCE):
            continue
        n = len(text)
        total_chars += n
        weighted += n * conf
        conf_sum += conf
        valid_lines += 1
    avg_conf = (conf_sum / valid_lines) if valid_lines else 0.0
    return weighted, avg_conf, total_chars


def _recognize_page_with_enhancement(
    engine,
    bgr_img,
    enhance_mode: str = "auto",
    auto_deskew: bool = False,
) -> Tuple[List[Any], Tuple[int, int], bool]:
    """
    根据增强模式与可选纠偏执行 RapidOCR 识别，返回 (result_items, (img_w, img_h), used_enhanced)。
    """
    orig_h, orig_w = bgr_img.shape[:2]
    work_img = bgr_img
    inv_mat = None
    if auto_deskew:
        work_img, inv_mat, _ = _deskew_bgr_image(bgr_img)

    h, w = work_img.shape[:2]

    if enhance_mode == "fast":
        res, _ = engine(work_img)
        items = list(res or [])
        if inv_mat is not None:
            return _map_boxes_affine(items, inv_mat, (orig_w, orig_h), (w, h)), (orig_w, orig_h), False
        return items, (w, h), False

    if enhance_mode == "blur":
        enh_img, _ = _enhance_blurry_image(work_img, upscale=True)
        eh, ew = enh_img.shape[:2]
        enh_res, _ = engine(enh_img)
        enh_score, enh_avg, enh_chars = _score_ocr_items(enh_res)
        chosen_items, chosen_size, used_enh = list(enh_res or []), (ew, eh), True
        if enh_chars == 0 or enh_avg < 0.80:
            raw_res, _ = engine(work_img)
            raw_score, raw_avg, _ = _score_ocr_items(raw_res)
            if raw_score > enh_score * 1.03 or (raw_score == enh_score and raw_avg > enh_avg):
                chosen_items, chosen_size, used_enh = list(raw_res or []), (w, h), False
        if inv_mat is not None:
            return _map_boxes_affine(chosen_items, inv_mat, (orig_w, orig_h), chosen_size), (orig_w, orig_h), used_enh
        return chosen_items, chosen_size, used_enh

    # auto: 智能自适应双通道
    sharpness, contrast = _measure_image_quality(work_img)
    raw_res, _ = engine(work_img)
    raw_score, raw_avg, raw_chars = _score_ocr_items(raw_res)

    needs_enhance = (
        (raw_chars == 0 and contrast > 6.0)
        or (raw_chars > 0 and raw_avg < 0.88)
        or (raw_chars > 0 and sharpness < 140.0 and raw_avg < 0.94)
    )
    if not needs_enhance:
        items = list(raw_res or [])
        if inv_mat is not None:
            return _map_boxes_affine(items, inv_mat, (orig_w, orig_h), (w, h)), (orig_w, orig_h), False
        return items, (w, h), False

    enh_img, _ = _enhance_blurry_image(work_img, upscale=(sharpness < 120.0 or raw_avg < 0.82))
    eh, ew = enh_img.shape[:2]
    enh_res, _ = engine(enh_img)
    enh_score, enh_avg, _ = _score_ocr_items(enh_res)

    if enh_score > raw_score * 1.02 or (abs(enh_score - raw_score) <= 1e-6 and enh_avg > raw_avg):
        chosen_items, chosen_size, used_enh = list(enh_res or []), (ew, eh), True
    else:
        chosen_items, chosen_size, used_enh = list(raw_res or []), (w, h), False

    if inv_mat is not None:
        return _map_boxes_affine(chosen_items, inv_mat, (orig_w, orig_h), chosen_size), (orig_w, orig_h), used_enh
    return chosen_items, chosen_size, used_enh


def _render_pdf_page_bgr(page, dpi: int):
    """按目标 DPI 渲染单页 PDF 为 BGR numpy 数组，并限制最大边防巨幅图纸 OOM。"""
    import cv2
    import fitz
    import numpy as np

    rect = page.rect
    base_scale = float(dpi) / 72.0
    max_dim = max(rect.width, rect.height, 1.0)
    if max_dim * base_scale > _RAPIDOCR_MAX_LONG_EDGE:
        base_scale = _RAPIDOCR_MAX_LONG_EDGE / max_dim
    mat = fitz.Matrix(base_scale, base_scale)
    pix = page.get_pixmap(matrix=mat, alpha=False)

    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    if pix.n == 1:
        return cv2.cvtColor(arr, cv2.COLOR_GRAY2BGR)
    if pix.n == 4:
        return cv2.cvtColor(arr, cv2.COLOR_RGBA2BGR)
    return cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)


def _insert_invisible_text_layer(
    page,
    items: List[Any],
    img_size: Tuple[int, int],
) -> int:
    """
    在保留 PDF 原版面、原图与矢量内容完全不变的前提下，
    使用 PyMuPDF render_mode=3 嵌入透明可搜索、可复制的 CJK/英文文本层。
    """
    import fitz

    img_w, img_h = img_size
    if not items or img_w <= 0 or img_h <= 0:
        return 0

    page_rect = page.rect
    if page_rect.width <= 0 or page_rect.height <= 0:
        return 0

    scale_x = page_rect.width / float(img_w)
    scale_y = page_rect.height / float(img_h)
    derot = page.derotation_matrix
    page_rot = int(getattr(page, "rotation", 0) or 0) % 360

    try:
        page.wrap_contents()
    except Exception:
        pass

    inserted_lines = 0
    for item in items:
        if not item or len(item) < 3:
            continue
        box, raw_text, conf = item[0], item[1], item[2]
        text = str(raw_text or "").strip()
        try:
            score = float(conf)
        except Exception:
            score = 0.0
        if not text or not (score >= _MIN_CONFIDENCE) or not box or len(box) < 4:
            continue

        try:
            pts = [(float(pt[0]) * scale_x + page_rect.x0, float(pt[1]) * scale_y + page_rect.y0) for pt in box[:4]]
            xs = [p[0] for p in pts]
            ys = [p[1] for p in pts]
            x0, x1 = min(xs), max(xs)
            y0, y1 = min(ys), max(ys)

            # 使用四边形真实边长而非 AABB，避免倾斜文字行（或纠偏逆映射后）字号膨胀与基线漂移
            import math
            edge_top = math.hypot(pts[1][0] - pts[0][0], pts[1][1] - pts[0][1])
            edge_bot = math.hypot(pts[2][0] - pts[3][0], pts[2][1] - pts[3][1])
            edge_left = math.hypot(pts[3][0] - pts[0][0], pts[3][1] - pts[0][1])
            edge_right = math.hypot(pts[2][0] - pts[1][0], pts[2][1] - pts[1][1])
            quad_w = max(2.0, (edge_top + edge_bot) / 2.0)
            quad_h = max(4.0, (edge_left + edge_right) / 2.0)
            aabb_w = max(2.0, x1 - x0)
            aabb_h = max(4.0, y1 - y0)

            is_vertical = (aabb_h > aabb_w * 2.2) and (len(text) >= 2)
            if is_vertical:
                char_w = min(quad_w, aabb_w)
                fontsize = max(4.0, min(char_w * 0.85, aabb_h / max(1, len(text)) * 0.95))
                baseline = fitz.Point(x0 + char_w * 0.14, y0) * derot
                page.insert_text(
                    baseline,
                    text,
                    fontname="china-ss",
                    fontsize=fontsize,
                    rotate=(page_rot + 270) % 360,
                    render_mode=3,
                )
            else:
                line_h = min(quad_h, aabb_h)
                line_w = max(quad_w, aabb_w)
                fontsize = max(4.0, min(72.0, line_h * 0.84))
                est_units = sum(0.55 if ord(ch) < 128 else 1.0 for ch in text)
                if est_units > 0:
                    max_fs_by_width = (line_w / est_units) * 1.15
                    fontsize = max(4.0, min(fontsize, max_fs_by_width))
                # 以四边形左下角（pts[3]）与下边中点折中锚定基线，兼顾倾斜行
                base_x = min(pts[0][0], pts[3][0])
                base_y = (pts[3][1] * 0.7 + pts[2][1] * 0.3) - line_h * 0.14
                baseline = fitz.Point(base_x, base_y) * derot
                page.insert_text(
                    baseline,
                    text,
                    fontname="china-ss",
                    fontsize=fontsize,
                    rotate=page_rot,
                    render_mode=3,
                )
            inserted_lines += 1
        except Exception:
            continue

    return inserted_lines


# ---------------------------------------------------------
# 多进程页级并发 Worker（顶层可序列化函数，兼容 Windows spawn & PyInstaller freeze_support）
# ---------------------------------------------------------
_MP_WORKER_ENGINE = None


def _ocr_mp_worker_init(use_cls: bool, intra_threads: int) -> None:
    global _MP_WORKER_ENGINE
    _MP_WORKER_ENGINE = _get_rapidocr_engine(use_cls=use_cls, intra_threads=intra_threads)


def _ocr_mp_worker_page(task: Tuple[str, int, int, str, bool]) -> Tuple[int, List[Any], Tuple[int, int], bool]:
    """子进程独立打开 PDF 仅渲染并识别指定页，极大降低 IPC 传输开销并绕过 Python GIL。"""
    import fitz

    pdf_path_str, page_idx, dpi, enhance_mode, auto_deskew = task
    engine = _MP_WORKER_ENGINE
    if engine is None:
        raise RuntimeError("子进程 RapidOCR 引擎初始化失败")
    with fitz.open(pdf_path_str) as doc:
        page = doc[page_idx]
        bgr = _render_pdf_page_bgr(page, dpi)
    items, img_size, used_enh = _recognize_page_with_enhancement(
        engine,
        bgr,
        enhance_mode=enhance_mode,
        auto_deskew=auto_deskew,
    )
    return page_idx, items, img_size, used_enh


def _compute_ocr_workers(pages_count: int) -> int:
    cpu_cnt = os.cpu_count() or 2
    # 预留核给系统响应，最多 4 进程防止内存膨胀（每进程 ~120MB ONNX 运行时）
    max_workers = max(1, min(4, cpu_cnt // 2 if cpu_cnt >= 4 else 1))
    return min(max_workers, max(1, pages_count))


def _run_single_rapidocr(
    path: Path,
    enhance_mode: str = "auto",
    dpi: int = 220,
    skip_existing_text: bool = False,
    report_page_progress: bool = True,
    auto_deskew: bool = False,
    detect_inverted: bool = False,
    parallel: bool = True,
) -> Dict[str, Any]:
    """使用 RapidOCR AI 引擎 (PP-OCRv6/v5/v4) + 多进程页级并发 + OpenCV 清晰度增强/纠偏。"""
    import fitz

    engine = _get_rapidocr_engine(use_cls=detect_inverted)
    if engine is None:
        return {
            "status": "error",
            "msg": "RapidOCR AI 引擎未就绪，请检查 rapidocr / rapidocr-onnxruntime 依赖是否完整安装",
            "data": None,
        }

    output_path = path.parent / f"{path.stem}_可搜索.pdf"
    tmp_output_path = output_path.with_name(
        f"{output_path.stem}__tmp__{uuid.uuid4().hex[:8]}.pdf"
    )
    keep_tmp = False
    mode_label = {
        "auto": "智能自适应增强",
        "blur": "深度模糊修复",
        "fast": "极速原图",
    }.get(enhance_mode, enhance_mode)
    backend_name = getattr(engine, "backend_label", "RapidOCR AI")

    try:
        with fitz.open(str(path)) as doc:
            if getattr(doc, "needs_pass", False):
                msg = "PDF 受打开密码保护，请先使用「PDF 权限解密」解除密码限制"
                push_heartbeat_log(f"❌ [{path.name}] {msg}")
                return {"status": "error", "msg": msg, "data": None}

            total_pages = len(doc)
            if total_pages == 0:
                msg = "PDF 不包含任何页面"
                push_heartbeat_log(f"❌ [{path.name}] {msg}")
                return {"status": "error", "msg": msg, "data": None}

            # 预筛选需识别页码
            pages_to_ocr: List[int] = []
            skipped_pages = 0
            for page_idx in range(total_pages):
                if skip_existing_text and len(doc[page_idx].get_text("text").strip()) >= 15:
                    skipped_pages += 1
                else:
                    pages_to_ocr.append(page_idx)

            workers = _compute_ocr_workers(len(pages_to_ocr)) if (parallel and isinstance(engine, _RapidOCRAdapter)) else 1
            use_mp = workers > 1 and len(pages_to_ocr) >= 3

            flags = [mode_label, f"{dpi} DPI"]
            if use_mp:
                flags.append(f"{workers} 进程并发")
            if auto_deskew:
                flags.append("倾斜纠偏")
            if detect_inverted:
                flags.append("倒置检测")

            push_heartbeat_log(
                f"▶ 启动 {backend_name}: {path.name} ({total_pages} 页 · {' · '.join(flags)})"
            )

            enhanced_pages = 0
            total_lines = 0
            start_ts = time.time()

            if use_mp:
                if getattr(bridge, "is_cancelled", lambda: False)():
                    push_heartbeat_log(f"[!] [{path.name}] OCR 任务已由用户中止")
                    return {"status": "cancelled", "msg": "OCR 任务已由用户中止", "data": None}

                cpu_cnt = os.cpu_count() or 4
                per_worker_threads = max(1, min(2, cpu_cnt // workers))
                ctx = multiprocessing.get_context("spawn")

                tasks = [
                    (str(path), p_idx, dpi, enhance_mode, auto_deskew)
                    for p_idx in pages_to_ocr
                ]
                completed_cnt = skipped_pages
                page_results: Dict[int, Tuple[List[Any], Tuple[int, int], bool]] = {}
                mp_failed_exc: Optional[Exception] = None

                executor = ProcessPoolExecutor(
                    max_workers=workers,
                    mp_context=ctx,
                    initializer=_ocr_mp_worker_init,
                    initargs=(detect_inverted, per_worker_threads),
                )

                def _kill_pool_procs():
                    procs = list((getattr(executor, "_processes", None) or {}).values())
                    for p in procs:
                        try:
                            if p.is_alive():
                                p.terminate()
                        except Exception:
                            pass
                    for p in procs:
                        try:
                            p.join(timeout=0.5)
                        except Exception:
                            pass

                aborted_or_failed = False
                if hasattr(bridge, "register_process"):
                    bridge.register_process(_kill_pool_procs)
                try:
                    futures = [executor.submit(_ocr_mp_worker_page, t) for t in tasks]
                    if getattr(bridge, "is_cancelled", lambda: False)():
                        aborted_or_failed = True
                        for f in futures:
                            f.cancel()
                        _kill_pool_procs()
                        push_heartbeat_log(f"[!] [{path.name}] OCR 任务已由用户中止")
                        return {"status": "cancelled", "msg": "OCR 任务已由用户中止", "data": None}

                    for fut in as_completed(futures):
                        if getattr(bridge, "is_cancelled", lambda: False)():
                            aborted_or_failed = True
                            for f in futures:
                                f.cancel()
                            _kill_pool_procs()
                            push_heartbeat_log(f"[!] [{path.name}] OCR 任务已由用户中止")
                            return {"status": "cancelled", "msg": "OCR 任务已由用户中止", "data": None}

                        p_idx, items, img_size, used_enh = fut.result()
                        page_results[p_idx] = (items, img_size, used_enh)
                        completed_cnt += 1
                        if used_enh:
                            enhanced_pages += 1
                        if report_page_progress and hasattr(bridge, "update_progress"):
                            bridge.update_progress(
                                completed_cnt,
                                total_pages,
                                f"{backend_name} {path.name}: 已识别 {completed_cnt}/{total_pages} 页",
                            )
                        enh_tag = " [模糊增强]" if used_enh else ""
                        push_heartbeat_log(
                            f"⏳ [{path.name}] 并发识别进度: {completed_cnt}/{total_pages} 页 (第 {p_idx + 1} 页 {len(items)} 行{enh_tag})"
                        )
                except Exception as mp_err:
                    aborted_or_failed = True
                    _kill_pool_procs()
                    if getattr(bridge, "is_cancelled", lambda: False)():
                        push_heartbeat_log(f"[!] [{path.name}] OCR 任务已由用户中止")
                        return {"status": "cancelled", "msg": "OCR 任务已由用户中止", "data": None}
                    mp_failed_exc = mp_err
                finally:
                    if hasattr(bridge, "unregister_process"):
                        bridge.unregister_process(_kill_pool_procs)
                    if aborted_or_failed:
                        _kill_pool_procs()
                    # 等待子进程彻底退出，避免 Windows 残留文件锁导致下游 TemporaryDirectory [WinError 32]
                    executor.shutdown(wait=True, cancel_futures=True)

                if mp_failed_exc is not None:
                    push_heartbeat_log(f"⚠️ 多进程池异常 ({mp_failed_exc})，自动回退单进程续跑剩余页面...")
                    for p_idx in pages_to_ocr:
                        if p_idx in page_results:
                            continue
                        if getattr(bridge, "is_cancelled", lambda: False)():
                            push_heartbeat_log(f"[!] [{path.name}] OCR 任务已由用户中止")
                            return {"status": "cancelled", "msg": "OCR 任务已由用户中止", "data": None}
                        bgr = _render_pdf_page_bgr(doc[p_idx], dpi)
                        items, img_size, used_enh = _recognize_page_with_enhancement(
                            engine, bgr, enhance_mode=enhance_mode, auto_deskew=auto_deskew
                        )
                        page_results[p_idx] = (items, img_size, used_enh)
                        completed_cnt += 1
                        if used_enh:
                            enhanced_pages += 1
                        if report_page_progress and hasattr(bridge, "update_progress"):
                            bridge.update_progress(
                                completed_cnt,
                                total_pages,
                                f"{backend_name} {path.name}: 已识别 {completed_cnt}/{total_pages} 页",
                            )

                # 主进程按页序无损写回透明文本层
                for p_idx in pages_to_ocr:
                    if getattr(bridge, "is_cancelled", lambda: False)():
                        push_heartbeat_log(f"[!] [{path.name}] OCR 任务已由用户中止")
                        return {"status": "cancelled", "msg": "OCR 任务已由用户中止", "data": None}
                    items, img_size, _ = page_results[p_idx]
                    total_lines += _insert_invisible_text_layer(doc[p_idx], items, img_size)
            else:
                for page_idx in range(total_pages):
                    if getattr(bridge, "is_cancelled", lambda: False)():
                        push_heartbeat_log(f"[!] [{path.name}] OCR 任务已由用户中止")
                        return {"status": "cancelled", "msg": "OCR 任务已由用户中止", "data": None}

                    page = doc[page_idx]
                    page_no = page_idx + 1

                    if report_page_progress and hasattr(bridge, "update_progress"):
                        bridge.update_progress(
                            page_idx,
                            total_pages,
                            f"{backend_name} {path.name}: 第 {page_no}/{total_pages} 页",
                        )

                    if skip_existing_text and page_idx not in pages_to_ocr:
                        push_heartbeat_log(
                            f"⏳ [{path.name}] 第 {page_no}/{total_pages} 页已含可搜索文本，自动跳过"
                        )
                        continue

                    bgr = _render_pdf_page_bgr(page, dpi)
                    items, img_size, used_enh = _recognize_page_with_enhancement(
                        engine,
                        bgr,
                        enhance_mode=enhance_mode,
                        auto_deskew=auto_deskew,
                    )
                    if used_enh:
                        enhanced_pages += 1

                    inserted = _insert_invisible_text_layer(page, items, img_size)
                    total_lines += inserted

                    enh_tag = " [模糊增强]" if used_enh else ""
                    push_heartbeat_log(
                        f"⏳ [{path.name}] AI 识别中: 第 {page_no}/{total_pages} 页 (识别 {inserted} 行{enh_tag})"
                    )

            if getattr(bridge, "is_cancelled", lambda: False)():
                push_heartbeat_log(f"[!] [{path.name}] OCR 任务已由用户中止")
                return {"status": "cancelled", "msg": "OCR 任务已由用户中止", "data": None}

            try:
                doc.save(str(tmp_output_path), garbage=3, deflate=True)
            except Exception:
                doc.save(str(tmp_output_path))

        if not tmp_output_path.exists():
            push_heartbeat_log(f"[!] [{path.name}] OCR 完成但未生成输出文件")
            return {"status": "error", "msg": f"{path.name} 未生成输出文件", "data": None}

        elapsed = time.time() - start_ts
        summary_note = f"共嵌入 {total_lines} 行透明文本"
        if enhanced_pages:
            summary_note += f"，其中 {enhanced_pages} 页触发模糊修复"
        if skipped_pages:
            summary_note += f"，跳过 {skipped_pages} 页已有文本"

        try:
            actual_output = publish_output(tmp_output_path, output_path)
            push_heartbeat_log(
                f"[√] [{path.name}] {backend_name} 完成 ({elapsed:.1f}s, {summary_note}) -> {actual_output.name}"
            )
            return {"status": "success", "msg": summary_note, "data": str(actual_output)}
        except OSError as exc:
            keep_tmp = True
            push_heartbeat_log(
                f"[!] [{path.name}] 保存失败，结果已保留为: {tmp_output_path.name} ({exc})"
            )
            return {"status": "success", "msg": summary_note, "data": str(tmp_output_path)}

    except Exception as e:
        if getattr(bridge, "is_cancelled", lambda: False)():
            push_heartbeat_log(f"[!] [{path.name}] OCR 任务已由用户中止")
            return {"status": "cancelled", "msg": "OCR 任务已由用户中止", "data": None}
        push_heartbeat_log(f"❌ [{path.name}] RapidOCR 处理失败: {str(e)}")
        return {"status": "error", "msg": f"RapidOCR 处理失败: {str(e)}", "data": None}

    finally:
        if tmp_output_path.exists() and not keep_tmp:
            try:
                tmp_output_path.unlink()
            except Exception:
                pass


# ---------------------------------------------------------
# 仅在 OCR 执行期间临时隐藏子进程窗口
# ---------------------------------------------------------
@contextmanager
def hidden_subprocess_windows():
    if sys.platform != "win32":
        yield
        return

    original_popen = subprocess.Popen
    spawned = []
    spawned_lock = threading.Lock()

    def _is_explorer_cmd(args: Any) -> bool:
        try:
            cmd = args[0] if args else ""
            if isinstance(cmd, (list, tuple)) and cmd:
                head = str(cmd[0]).lower()
            else:
                head = str(cmd).strip().lower()
            return head.startswith("explorer") or "\\explorer.exe" in head
        except Exception:
            return False

    class SilentPopen(original_popen):
        def __init__(self, *args: Any, **kwargs: Any) -> None:
            if _is_explorer_cmd(args):
                super().__init__(*args, **kwargs)
                return
            if getattr(bridge, "is_cancelled", lambda: False)():
                raise RuntimeError("任务已由用户中止")
            startupinfo = kwargs.get("startupinfo")
            if startupinfo is None:
                startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            startupinfo.wShowWindow = subprocess.SW_HIDE
            kwargs["startupinfo"] = startupinfo
            kwargs["creationflags"] = kwargs.get("creationflags", 0) | 0x08000000
            super().__init__(*args, **kwargs)
            with spawned_lock:
                spawned.append(self)
            if hasattr(bridge, "register_process"):
                bridge.register_process(self)
            if getattr(bridge, "is_cancelled", lambda: False)():
                try:
                    self.terminate()
                except Exception:
                    pass
                raise RuntimeError("任务已由用户中止")

    with _TESSERACT_GLOBAL_LOCK:
        subprocess.Popen = SilentPopen
        try:
            yield
        finally:
            subprocess.Popen = original_popen
            with spawned_lock:
                to_unreg = list(spawned)
                spawned.clear()
            for proc in to_unreg:
                if hasattr(bridge, "unregister_process"):
                    bridge.unregister_process(proc)


# ---------------------------------------------------------
# 进度流解析
# ---------------------------------------------------------
class OCRProgressStream:
    def __init__(self, file_name: str, report_page_progress: bool = True) -> None:
        self.file_name = file_name
        self.report_page_progress = report_page_progress
        self.pattern = re.compile(r"(\d+)/(\d+)")
        self.last_current = ""
        self.locked_total = ""
        self.original_stderr = sys.stderr
        self.last_update_time = time.time()

    def write(self, text: str) -> None:
        if self.original_stderr is not None:
            self.original_stderr.write(text)

        self.last_update_time = time.time()

        try:
            matches = self.pattern.findall(text)
            if not matches:
                return

            current, total = matches[-1]
            if total == "0":
                return

            if not self.locked_total:
                self.locked_total = total

            if total == self.locked_total and current != self.last_current:
                self.last_current = current
                push_heartbeat_log(
                    f"⏳ [{self.file_name}] OCR 扫描中: 第 {current} 页 / 共 {total} 页"
                )
                if self.report_page_progress and hasattr(bridge, "update_progress"):
                    bridge.update_progress(int(current), int(total), f"OCR {self.file_name}: {current}/{total} 页")
        except Exception:
            pass

    def flush(self) -> None:
        if self.original_stderr is not None:
            self.original_stderr.flush()

    def isatty(self) -> bool:
        return False


def _heartbeat_worker(file_name: str, stream: OCRProgressStream, stop_event: threading.Event) -> None:
    start_t = time.time()
    while not stop_event.wait(3):
        if time.time() - stream.last_update_time > 8:
            elapsed = int(time.time() - start_t)
            push_heartbeat_log(
                f"⏳ [{file_name}] 页面排版较复杂，底层正全力转码中... (已耗时 {elapsed}s)"
            )
            stream.last_update_time = time.time()


def _collect_pdf_files(target: Path) -> List[Path]:
    if target.is_file():
        if target.suffix.lower() == ".pdf":
            return [target]
        return []

    if target.is_dir():
        return sorted(
            [
                f for f in target.iterdir()
                if f.is_file()
                and f.suffix.lower() == ".pdf"
                and not f.name.startswith("~$")
                and not re.search(r"_可搜索(?:__tmp__[0-9a-fA-F]+| \(\d+\))?$", f.stem)
            ],
            key=lambda p: p.name.lower(),
        )

    return []


def _run_single_ocr(
    path: Path,
    safe_threads: int,
    skip_existing_text: bool = False,
    report_page_progress: bool = True,
) -> Dict[str, Any]:
    """Tesseract + OCRmyPDF 经典引擎执行入口（保留原签名以兼容外部调用与测试）。"""
    if ocrmypdf is None:
        return {"status": "error", "msg": "Tesseract / OCRmyPDF 引擎依赖未就绪", "data": None}
    output_path = path.parent / f"{path.stem}_可搜索.pdf"
    tmp_output_path = output_path.with_name(
        f"{output_path.stem}__tmp__{uuid.uuid4().hex[:8]}.pdf"
    )

    original_stderr = sys.stderr
    progress_stream = OCRProgressStream(path.name, report_page_progress=report_page_progress)
    stop_event = threading.Event()
    hb_thread = threading.Thread(
        target=_heartbeat_worker,
        args=(path.name, progress_stream, stop_event),
        daemon=True,
    )

    keep_tmp = False

    try:
        tessdata_dir = _ensure_tessdata_ready()
        if not tessdata_dir.exists() or not tessdata_dir.is_dir():
            msg = (
                "OCR 运行库缺少 tessdata 语言包目录。请确认打包目录中存在 "
                "runtime\\Tesseract\\tessdata，并且里面至少包含 chi_sim.traineddata 和 eng.traineddata。"
            )
            push_heartbeat_log(f"❌ [{path.name}] {msg}")
            return {"status": "error", "msg": msg, "data": None}

        if not (tessdata_dir / "chi_sim.traineddata").exists():
            msg = f"OCR 运行库缺少中文语言包: {tessdata_dir / 'chi_sim.traineddata'}"
            push_heartbeat_log(f"❌ [{path.name}] {msg}")
            return {"status": "error", "msg": msg, "data": None}

        if not (tessdata_dir / "eng.traineddata").exists():
            msg = f"OCR 运行库缺少英文语言包: {tessdata_dir / 'eng.traineddata'}"
            push_heartbeat_log(f"❌ [{path.name}] {msg}")
            return {"status": "error", "msg": msg, "data": None}

        push_heartbeat_log(
            f"▶ 启动 Tesseract 引擎: {path.name} (分配 {safe_threads} 个线程以保障系统平稳)"
        )
        push_heartbeat_log(f"[*] Tesseract: {TESS_DIR}")
        push_heartbeat_log(f"[*] Tessdata source: {TESSDATA_SOURCE_DIR}")
        push_heartbeat_log(f"[*] Tessdata runtime: {tessdata_dir}")

        sys.stderr = progress_stream
        hb_thread.start()

        ocr_kwargs: Dict[str, Any] = {
            "language": ["chi_sim", "eng"],
            "output_type": "pdf",
            "jobs": safe_threads,
            "optimize": 1,
            "fast_web_view": 999,
            "skip_big": 15,
            "progress_bar": True,
        }
        if skip_existing_text:
            ocr_kwargs["skip_text"] = True
        else:
            ocr_kwargs["force_ocr"] = True

        # ocrmypdf force_ocr=True 栅格化重建页面时会剥离页面 /Annots 链接，提前暂存并在完成后无损补回
        preserved_links_snap = None
        if not skip_existing_text:
            try:
                import core_pipeline
                snap = core_pipeline._extract_pdf_structure(path)
                if snap and snap.get("page_links"):
                    preserved_links_snap = {
                        "page_count": snap["page_count"],
                        "page_sizes": snap["page_sizes"],
                        "toc": [],
                        "page_links": snap["page_links"],
                    }
            except Exception:
                preserved_links_snap = None

        with hidden_subprocess_windows():
            ocrmypdf.ocr(str(path), str(tmp_output_path), **ocr_kwargs)

        sys.stderr = original_stderr

        if not tmp_output_path.exists():
            push_heartbeat_log(f"[!] [{path.name}] OCR 完成但未生成输出文件")
            return {"status": "error", "msg": f"{path.name} 未生成输出文件", "data": None}

        if preserved_links_snap is not None:
            try:
                import fitz
                import core_pipeline
                with fitz.open(str(tmp_output_path)) as chk_doc:
                    existing_links = sum(len(p.get_links() or []) for p in chk_doc)
                    same_pages = len(chk_doc) == preserved_links_snap["page_count"]
                if same_pages and existing_links == 0:
                    _, r_lnk = core_pipeline._restore_pdf_structure(tmp_output_path, preserved_links_snap)
                    if r_lnk > 0:
                        push_heartbeat_log(f"  └─ 已补回 Tesseract 强制重绘剥离的页内跳转链接 ({r_lnk} 处)")
            except Exception:
                pass

        try:
            actual_output = publish_output(tmp_output_path, output_path)
            push_heartbeat_log(f"[√] [{path.name}] OCR 完成 -> {actual_output.name}")
            return {"status": "success", "msg": "", "data": str(actual_output)}
        except OSError as exc:
            keep_tmp = True
            push_heartbeat_log(f"[!] [{path.name}] 保存失败，结果已保留为: {tmp_output_path.name} ({exc})")
            return {"status": "success", "msg": "", "data": str(tmp_output_path)}

    except Exception as e:
        sys.stderr = original_stderr
        if getattr(bridge, "is_cancelled", lambda: False)():
            push_heartbeat_log(f"[!] [{path.name}] OCR 任务已由用户中止")
            return {"status": "cancelled", "msg": "OCR 任务已由用户中止", "data": None}
        push_heartbeat_log(f"❌ [{path.name}] OCR 处理失败: {str(e)}")
        return {"status": "error", "msg": f"OCR 处理失败: {str(e)}", "data": None}

    finally:
        stop_event.set()
        try:
            hb_thread.join(timeout=1.0)
        except Exception:
            pass

        sys.stderr = original_stderr

        if tmp_output_path.exists() and not keep_tmp:
            try:
                tmp_output_path.unlink()
            except Exception:
                pass


def _parse_dpi(dpi_value: Any) -> int:
    if isinstance(dpi_value, bool):
        raise ValueError("识别清晰度 DPI 必须为有效整数（100 ~ 400）")
    try:
        parsed = int(float(dpi_value))
    except Exception:
        raise ValueError("识别清晰度 DPI 必须为有效整数（100 ~ 400）")
    if not (100 <= parsed <= 400):
        raise ValueError("识别清晰度 DPI 超出安全范围（仅支持 100 ~ 400）")
    return parsed


@bridge.expose
def run_ocr(
    target_path: str,
    engine: str = "rapidocr",
    enhance_mode: str = "auto",
    dpi: Any = 220,
    skip_existing_text: bool = False,
    auto_deskew: bool = False,
    detect_inverted: bool = False,
    parallel: bool = True,
) -> Dict[str, Any]:
    try:
        if not (target_path or "").strip():
            return {"status": "error", "msg": "请选择要识别的 PDF 文件或文件夹", "data": None}

        chosen_engine = (str(engine or "rapidocr")).strip().lower()
        if chosen_engine not in _VALID_ENGINES:
            return {"status": "error", "msg": f"不支持的 OCR 引擎: {engine}", "data": None}

        chosen_enhance = (str(enhance_mode or "auto")).strip().lower()
        if chosen_enhance not in _VALID_ENHANCE_MODES:
            return {"status": "error", "msg": f"不支持的图像增强模式: {enhance_mode}", "data": None}

        try:
            resolved_dpi = _parse_dpi(dpi)
        except ValueError as ve:
            return {"status": "error", "msg": str(ve), "data": None}

        skip_text_flag = bool(skip_existing_text)
        deskew_flag = bool(auto_deskew)
        invert_flag = bool(detect_inverted)
        parallel_flag = bool(parallel)

        target = Path(target_path.strip())
        file_paths = _collect_pdf_files(target)

        if not file_paths:
            return {
                "status": "error",
                "msg": "选定路径中未找到有效的 PDF 文件",
                "data": None,
            }

        rapid_engine = _get_rapidocr_engine(use_cls=invert_flag) if chosen_engine == "rapidocr" else None
        if chosen_engine == "rapidocr" and rapid_engine is None:
            push_heartbeat_log("⚠️ RapidOCR AI 引擎不可用，自动回退至本地 Tesseract 引擎")
            chosen_engine = "tesseract"

        hardware_threads = multiprocessing.cpu_count()
        safe_threads = max(1, hardware_threads - 2)

        success_count = 0
        failed_msgs: List[str] = []
        last_output: str = ""
        last_detail: str = ""

        for idx, path in enumerate(file_paths, 1):
            if getattr(bridge, "is_cancelled", lambda: False)():
                return {
                    "status": "cancelled",
                    "msg": f"任务已中止（已完成 {success_count}/{len(file_paths)} 个）",
                    "data": {"output_path": str(target if target.is_dir() else target.parent)},
                }
            if hasattr(bridge, "update_progress"):
                bridge.update_progress(idx - 1, len(file_paths), f"OCR {path.name} ({idx}/{len(file_paths)})")

            if chosen_engine == "rapidocr":
                result = _run_single_rapidocr(
                    path,
                    enhance_mode=chosen_enhance,
                    dpi=resolved_dpi,
                    skip_existing_text=skip_text_flag,
                    report_page_progress=(len(file_paths) == 1),
                    auto_deskew=deskew_flag,
                    detect_inverted=invert_flag,
                    parallel=parallel_flag,
                )
            else:
                result = _run_single_ocr(
                    path,
                    safe_threads,
                    skip_existing_text=skip_text_flag,
                    report_page_progress=(len(file_paths) == 1),
                )

            if result.get("status") == "success":
                success_count += 1
                last_output = str(result.get("data") or "")
                last_detail = str(result.get("msg") or "")
            elif result.get("status") == "cancelled":
                return {
                    "status": "cancelled",
                    "msg": f"任务已中止（已完成 {success_count}/{len(file_paths)} 个）",
                    "data": {"output_path": str(target if target.is_dir() else target.parent)},
                }
            else:
                failed_msgs.append(f"{path.name}: {result.get('msg', '未知错误')}")
                if target.is_file():
                    return result
            if hasattr(bridge, "update_progress"):
                bridge.update_progress(idx, len(file_paths), f"OCR 已完成 {idx}/{len(file_paths)}")

        if success_count == 0:
            return {
                "status": "error",
                "msg": failed_msgs[0] if failed_msgs else "OCR 处理失败",
                "data": None,
            }

        output_ref = last_output if target.is_file() and last_output else str(target if target.is_dir() else target.parent)
        engine_label = getattr(rapid_engine, "backend_label", "RapidOCR AI") if chosen_engine == "rapidocr" else "Tesseract"
        if failed_msgs:
            return {
                "status": "partial",
                "msg": f"部分完成（{engine_label}）：成功 {success_count}/{len(file_paths)} 个，失败 {len(failed_msgs)} 个",
                "data": {"output_path": output_ref},
            }

        msg = f"共处理 {success_count} 个文件（{engine_label}）"
        if target.is_file() and last_detail:
            msg = f"识别完成（{engine_label} · {last_detail}）"
        return {
            "status": "success",
            "msg": msg,
            "data": {"output_path": output_ref},
        }

    except Exception as e:
        import traceback

        push_heartbeat_log(f"❌ [致命] OCR 引擎异常: {str(e)}")
        push_heartbeat_log(traceback.format_exc())
        return {"status": "error", "msg": str(e), "data": None}
