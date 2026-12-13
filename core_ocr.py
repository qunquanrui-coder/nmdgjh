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

    # 兜底：在 runtime/Tesseract 下递归找 tessdata，避免打包目录层级变化导致失效。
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
    # 使用固定英文路径，避免 Tesseract/MinGW 在中文目录下误报 tessdata 不存在。
    return Path(r"C:\Users\Public\QuanQuanTreasureBox\tessdata")


def _copy_tessdata_tree(src: Path, dst: Path) -> bool:
    try:
        if not src.exists() or not src.is_dir():
            return False
        dst.mkdir(parents=True, exist_ok=True)

        # 复制整个 tessdata 目录，包括 traineddata、configs、tessconfigs。
        for item in src.iterdir():
            target = dst / item.name
            if item.is_dir():
                shutil.copytree(item, target, dirs_exist_ok=True)
            elif item.is_file():
                # 只在源文件更新或目标不存在时复制，避免每次启动都重写 70MB+ 语言包。
                if (not target.exists()) or item.stat().st_mtime > target.stat().st_mtime or item.stat().st_size != target.stat().st_size:
                    shutil.copy2(item, target)
        return (dst / "chi_sim.traineddata").exists() and (dst / "eng.traineddata").exists()
    except Exception:
        return False


def _prepare_tessdata_for_tesseract(src: Path) -> Path:
    """
    Windows 版 Tesseract/MinGW 在某些环境下无法可靠读取中文路径，
    会出现“目录实际存在但 TESSDATA_PREFIX 报不存在”的问题。
    这里把 tessdata 缓存到固定英文目录，再把 TESSDATA_PREFIX 指向该目录。
    """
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
    """延迟将中文路径下的 tessdata 同步至 ASCII 缓存目录，避免拖慢程序启动。"""
    global TESSDATA_DIR, _TESSDATA_SYNCED
    with _TESSDATA_LOCK:
        # 若测试或外部已覆盖 TESSDATA_DIR，直接尊重覆盖值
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
# RapidOCR AI 引擎（PP-OCRv4 ONNX 延迟单例 + 模糊件图像增强）
# ---------------------------------------------------------
_RAPIDOCR_ENGINE = None
_RAPIDOCR_INIT_ATTEMPTED = False
_RAPIDOCR_LOCK = threading.Lock()
_RAPIDOCR_MAX_LONG_EDGE = 4200
_MIN_CONFIDENCE = 0.35
_VALID_ENGINES = {"rapidocr", "tesseract"}
_VALID_ENHANCE_MODES = {"auto", "blur", "fast"}


def _get_rapidocr_engine():
    """延迟加载 RapidOCR (PP-OCRv4 ONNX) 并确认 OpenCV/PyMuPDF/NumPy 就绪，纯本地离线运行。"""
    global _RAPIDOCR_ENGINE, _RAPIDOCR_INIT_ATTEMPTED
    if _RAPIDOCR_ENGINE is not None:
        return _RAPIDOCR_ENGINE
    if _RAPIDOCR_INIT_ATTEMPTED:
        return _RAPIDOCR_ENGINE
    with _RAPIDOCR_LOCK:
        if _RAPIDOCR_ENGINE is not None or _RAPIDOCR_INIT_ATTEMPTED:
            return _RAPIDOCR_ENGINE
        _RAPIDOCR_INIT_ATTEMPTED = True
        try:
            import cv2  # noqa: F401
            import fitz  # noqa: F401
            import numpy  # noqa: F401
            from rapidocr_onnxruntime import RapidOCR
            _RAPIDOCR_ENGINE = RapidOCR()
        except Exception as exc:
            logging.getLogger("core_ocr").warning("RapidOCR init failed: %s", exc)
            _RAPIDOCR_ENGINE = None
        return _RAPIDOCR_ENGINE


def _measure_image_quality(bgr_img) -> Tuple[float, float]:
    """评估图像锐度（拉普拉斯方差）与局部对比度（灰度标准差）。"""
    import cv2

    gray = cv2.cvtColor(bgr_img, cv2.COLOR_BGR2GRAY)
    sharpness = float(cv2.Laplacian(gray, cv2.CV_64F).var())
    contrast = float(gray.std())
    return sharpness, contrast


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
    # 轻微保边去噪，降低扫描噪点干扰但保留中文细笔画
    denoised = cv2.bilateralFilter(gray, d=5, sigmaColor=35, sigmaSpace=35)
    # CLAHE 局部对比度增强，挽救淡字与阴影区域
    clahe = cv2.createCLAHE(clipLimit=2.4, tileGridSize=(8, 8))
    contrasted = clahe.apply(denoised)
    # 非锐化掩模突出文字边缘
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
        if not text or conf < _MIN_CONFIDENCE:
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
) -> Tuple[List[Any], Tuple[int, int], bool]:
    """
    根据增强模式执行 RapidOCR 识别，返回 (result_items, (img_w, img_h), used_enhanced)。
    """
    h, w = bgr_img.shape[:2]

    if enhance_mode == "fast":
        res, _ = engine(bgr_img)
        return list(res or []), (w, h), False

    if enhance_mode == "blur":
        enh_img, _ = _enhance_blurry_image(bgr_img, upscale=True)
        eh, ew = enh_img.shape[:2]
        enh_res, _ = engine(enh_img)
        enh_score, enh_avg, enh_chars = _score_ocr_items(enh_res)
        # 若增强后置信度偏低或未检出文字，回退比对原图以防过度锐化导致噪点误检
        if enh_chars == 0 or enh_avg < 0.80:
            raw_res, _ = engine(bgr_img)
            raw_score, raw_avg, _ = _score_ocr_items(raw_res)
            if raw_score > enh_score * 1.03 or (raw_score == enh_score and raw_avg > enh_avg):
                return list(raw_res or []), (w, h), False
        return list(enh_res or []), (ew, eh), True

    # auto: 智能自适应双通道（先评清晰度与原图识别，若模糊/低置信度则自动触发增强复核择优）
    sharpness, contrast = _measure_image_quality(bgr_img)
    raw_res, _ = engine(bgr_img)
    raw_score, raw_avg, raw_chars = _score_ocr_items(raw_res)

    needs_enhance = (
        (raw_chars == 0 and contrast > 6.0)
        or (raw_chars > 0 and raw_avg < 0.88)
        or (raw_chars > 0 and sharpness < 140.0 and raw_avg < 0.94)
    )
    if not needs_enhance:
        return list(raw_res or []), (w, h), False

    enh_img, _ = _enhance_blurry_image(bgr_img, upscale=(sharpness < 120.0 or raw_avg < 0.82))
    eh, ew = enh_img.shape[:2]
    enh_res, _ = engine(enh_img)
    enh_score, enh_avg, _ = _score_ocr_items(enh_res)

    if enh_score > raw_score * 1.02 or (abs(enh_score - raw_score) <= 1e-6 and enh_avg > raw_avg):
        return list(enh_res or []), (ew, eh), True
    return list(raw_res or []), (w, h), False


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
        if not text or score < _MIN_CONFIDENCE or not box or len(box) < 4:
            continue

        try:
            xs = [float(pt[0]) * scale_x + page_rect.x0 for pt in box]
            ys = [float(pt[1]) * scale_y + page_rect.y0 for pt in box]
            x0, x1 = min(xs), max(xs)
            y0, y1 = min(ys), max(ys)
            box_w = max(2.0, x1 - x0)
            box_h = max(4.0, y1 - y0)

            # 检测竖排文本（高度显著大于宽度且含多个字符）；
            # PyMuPDF insert_text 使用未旋转坐标系，需用 derotation_matrix + rotate 补偿页面旋转
            is_vertical = (box_h > box_w * 2.2) and (len(text) >= 2)
            if is_vertical:
                fontsize = max(4.0, min(box_w * 0.85, box_h / max(1, len(text)) * 0.95))
                baseline = fitz.Point(x0 + box_w * 0.14, y0) * derot
                page.insert_text(
                    baseline,
                    text,
                    fontname="china-ss",
                    fontsize=fontsize,
                    rotate=(page_rot + 270) % 360,
                    render_mode=3,
                )
            else:
                # 估算合适字号并按框宽自适应，避免选中高亮溢出文本区域
                fontsize = max(4.0, min(72.0, box_h * 0.84))
                # 粗略估算文本宽度：中文全角约 1.0*fs，ASCII 约 0.55*fs
                est_units = sum(0.55 if ord(ch) < 128 else 1.0 for ch in text)
                if est_units > 0:
                    max_fs_by_width = (box_w / est_units) * 1.15
                    fontsize = max(4.0, min(fontsize, max_fs_by_width))
                baseline = fitz.Point(x0, y1 - box_h * 0.14) * derot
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


def _run_single_rapidocr(
    path: Path,
    enhance_mode: str = "auto",
    dpi: int = 220,
    skip_existing_text: bool = False,
    report_page_progress: bool = True,
) -> Dict[str, Any]:
    """使用 RapidOCR AI 引擎 + OpenCV 清晰度增强，对单个 PDF 无损嵌入透明文本层。"""
    import cv2
    import fitz
    import numpy as np

    engine = _get_rapidocr_engine()
    if engine is None:
        return {
            "status": "error",
            "msg": "RapidOCR AI 引擎未就绪，请检查 rapidocr-onnxruntime 依赖是否完整安装",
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

            push_heartbeat_log(
                f"▶ 启动 RapidOCR AI 引擎: {path.name} ({total_pages} 页 · {mode_label} · {dpi} DPI)"
            )

            enhanced_pages = 0
            skipped_pages = 0
            total_lines = 0
            start_ts = time.time()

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
                        f"RapidOCR {path.name}: 第 {page_no}/{total_pages} 页",
                    )

                if skip_existing_text and len(page.get_text("text").strip()) >= 15:
                    skipped_pages += 1
                    push_heartbeat_log(
                        f"⏳ [{path.name}] 第 {page_no}/{total_pages} 页已含可搜索文本，自动跳过"
                    )
                    continue

                # 按目标 DPI 渲染，但限制单页最长边防止巨幅图纸内存溢出
                rect = page.rect
                base_scale = float(dpi) / 72.0
                max_dim = max(rect.width, rect.height, 1.0)
                if max_dim * base_scale > _RAPIDOCR_MAX_LONG_EDGE:
                    base_scale = _RAPIDOCR_MAX_LONG_EDGE / max_dim
                mat = fitz.Matrix(base_scale, base_scale)
                pix = page.get_pixmap(matrix=mat, alpha=False)

                arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
                if pix.n == 1:
                    bgr = cv2.cvtColor(arr, cv2.COLOR_GRAY2BGR)
                elif pix.n == 4:
                    bgr = cv2.cvtColor(arr, cv2.COLOR_RGBA2BGR)
                else:
                    bgr = cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)

                items, img_size, used_enh = _recognize_page_with_enhancement(
                    engine,
                    bgr,
                    enhance_mode=enhance_mode,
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
                f"[√] [{path.name}] RapidOCR 完成 ({elapsed:.1f}s, {summary_note}) -> {actual_output.name}"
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

        with hidden_subprocess_windows():
            ocrmypdf.ocr(str(path), str(tmp_output_path), **ocr_kwargs)

        sys.stderr = original_stderr

        if not tmp_output_path.exists():
            push_heartbeat_log(f"[!] [{path.name}] OCR 完成但未生成输出文件")
            return {"status": "error", "msg": f"{path.name} 未生成输出文件", "data": None}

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

        target = Path(target_path.strip())
        file_paths = _collect_pdf_files(target)

        if not file_paths:
            return {
                "status": "error",
                "msg": "选定路径中未找到有效的 PDF 文件",
                "data": None,
            }

        # 若选择 RapidOCR 但本地未安装/初始化失败，自动提示并安全回退到 Tesseract
        if chosen_engine == "rapidocr" and _get_rapidocr_engine() is None:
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
        engine_label = "RapidOCR AI" if chosen_engine == "rapidocr" else "Tesseract"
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
