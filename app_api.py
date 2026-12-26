# -*- coding: utf-8 -*-

from __future__ import annotations

import gc
import importlib
import importlib.util
import json
import logging
import os
import shutil
import subprocess
import sys
import threading
import traceback
import tkinter as tk
from pathlib import Path
from tkinter import filedialog

import pythoncom
import webview
import bridge

_logger = logging.getLogger("app_api")
_ORIGINAL_POPEN = subprocess.Popen

APP_VERSION = "2.6.1"

# 按接口名延迟加载对应核心模块，避免应用启动时一次性导入全部重型库
LAZY_MODULE_MAP = {
    "run_rm_blank": "core_blank_page",
    "preview_pdf_blank_pages": "core_blank_page",
    "run_rm_blank_selected_pages": "core_blank_page",
    "run_pdf2word": "core_pdf2word",
    "run_split": "core_split",
    "handle_file_selection": "core_word_split",
    "get_word_outline": "core_word_split",
    "run_word_split": "core_word_split",
    "run_word_merge": "core_word_merge",
    "run_word_format": "core_word_format",
    "preview_word_format": "core_word_format",
    "run_tender_check": "core_tender_check",
    "run_tender_sanitize": "core_tender_check",
    "run_unlock": "core_unlock",
    "run_compress": "core_compress",
    "run_img2pdf": "core_img2pdf",
    "run_word2pdf": "core_word2pdf",
    "run_pdf2img": "core_pdf2img",
    "run_invoice": "core_invoice",
    "run_diff": "core_diff",
    "run_ocr": "core_ocr",
    "run_ocr_extract": "core_ocr_extract",
    "run_pdf_cleaner": "core_pdf_cleaner",
    "run_pdf_replace": "core_pdf_replace",
    "run_pdf_merge": "core_pdf_merge",
    "run_pdf_watermark": "core_pdf_watermark",
    "run_pipeline": "core_pipeline",
}

_FILE_FILTERS = {
    "pdf": {
        "webview": ("PDF 文档 (*.pdf)", "所有文件 (*.*)"),
        "tk": [("PDF 文档", "*.pdf"), ("所有文件", "*.*")],
    },
    "word": {
        "webview": ("Word 文档 (*.docx;*.doc)", "所有文件 (*.*)"),
        "tk": [("Word 文档", "*.docx *.doc"), ("所有文件", "*.*")],
    },
    "word_pdf": {
        "webview": ("Word 与 PDF 文档 (*.docx;*.doc;*.pdf)", "PDF 文档 (*.pdf)", "Word 文档 (*.docx;*.doc)", "所有文件 (*.*)"),
        "tk": [("Word 与 PDF 文档", "*.docx *.doc *.pdf"), ("PDF 文档", "*.pdf"), ("Word 文档", "*.docx *.doc"), ("所有文件", "*.*")],
    },
    "office": {
        "webview": ("Office 文档 (*.docx;*.doc;*.xlsx;*.xls)", "Word 文档 (*.docx;*.doc)", "Excel 工作簿 (*.xlsx;*.xls)", "所有文件 (*.*)"),
        "tk": [("Office 文档", "*.docx *.doc *.xlsx *.xls"), ("Word 文档", "*.docx *.doc"), ("Excel 工作簿", "*.xlsx *.xls"), ("所有文件", "*.*")],
    },
    "diff": {
        "webview": ("Word Excel 与 PDF 文档 (*.docx;*.xlsx;*.pdf)", "Word 文档 (*.docx)", "Excel 工作簿 (*.xlsx)", "PDF 文档 (*.pdf)", "所有文件 (*.*)"),
        "tk": [("Word Excel 与 PDF 文档", "*.docx *.xlsx *.pdf"), ("Word 文档", "*.docx"), ("Excel 工作簿", "*.xlsx"), ("PDF 文档", "*.pdf"), ("所有文件", "*.*")],
    },
    "tender": {
        "webview": ("标书文档 (*.docx;*.pdf;*.doc)", "Word 文档 (*.docx;*.doc)", "PDF 文档 (*.pdf)", "所有文件 (*.*)"),
        "tk": [("标书文档", "*.docx *.pdf *.doc"), ("Word 文档", "*.docx *.doc"), ("PDF 文档", "*.pdf"), ("所有文件", "*.*")],
    },
    "pdf_or_image": {
        "webview": ("PDF 或图片 (*.pdf;*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff;*.webp)", "PDF 文档 (*.pdf)", "图片文件 (*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff;*.webp)", "所有文件 (*.*)"),
        "tk": [("PDF 或图片", "*.pdf *.jpg *.jpeg *.png *.bmp *.tif *.tiff *.webp"), ("PDF 文档", "*.pdf"), ("图片文件", "*.jpg *.jpeg *.png *.bmp *.tif *.tiff *.webp"), ("所有文件", "*.*")],
    },
    "image": {
        "webview": ("图片文件 (*.png;*.jpg;*.jpeg;*.bmp;*.webp;*.tif;*.tiff)", "所有文件 (*.*)"),
        "tk": [("图片文件", "*.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff"), ("所有文件", "*.*")],
    },
    "pipeline": {
        "webview": (
            "PDF 与 Office 及图片 (*.pdf;*.docx;*.doc;*.xlsx;*.xls;*.jpg;*.jpeg;*.png;*.bmp;*.webp;*.tif;*.tiff)",
            "PDF 文档 (*.pdf)",
            "Office 文档 (*.docx;*.doc;*.xlsx;*.xls)",
            "图片文件 (*.jpg;*.jpeg;*.png;*.bmp;*.webp;*.tif;*.tiff)",
            "所有文件 (*.*)",
        ),
        "tk": [
            ("PDF 与 Office 及图片", "*.pdf *.docx *.doc *.xlsx *.xls *.jpg *.jpeg *.png *.bmp *.webp *.tif *.tiff"),
            ("PDF 文档", "*.pdf"),
            ("Office 文档", "*.docx *.doc *.xlsx *.xls"),
            ("图片文件", "*.jpg *.jpeg *.png *.bmp *.tif *.tiff *.webp"),
            ("所有文件", "*.*"),
        ],
    },
}

_last_dir_lock = threading.Lock()
_last_dir_cache: str = ""


def _get_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


_writable_log_dir_cache: Path | None = None
_log_dir_lock = threading.Lock()


def _get_writable_log_dir() -> Path:
    global _writable_log_dir_cache
    if _writable_log_dir_cache is not None:
        return _writable_log_dir_cache
    with _log_dir_lock:
        if _writable_log_dir_cache is not None:
            return _writable_log_dir_cache
        base_dir = _get_base_dir()
        candidates = [base_dir / "logs"]
        local_app = os.environ.get("LOCALAPPDATA")
        if local_app:
            candidates.append(Path(local_app) / "QuanMoDoc" / "logs")
        else:
            candidates.append(Path.home() / ".quanmodoc" / "logs")
        probe_name = f".write_probe_{os.getpid()}_{threading.get_ident()}"
        for cand in candidates:
            try:
                cand.mkdir(parents=True, exist_ok=True)
                probe = cand / probe_name
                probe.write_text("ok", encoding="utf-8")
                probe.unlink(missing_ok=True)
                _writable_log_dir_cache = cand
                return cand
            except OSError:
                continue
        _writable_log_dir_cache = candidates[-1]
        return _writable_log_dir_cache


def _prefs_file() -> Path:
    return _get_writable_log_dir() / "user_state.json"


def _get_last_dir() -> str:
    global _last_dir_cache
    with _last_dir_lock:
        if _last_dir_cache and Path(_last_dir_cache).is_dir():
            return _last_dir_cache
        try:
            pf = _prefs_file()
            if pf.exists():
                data = json.loads(pf.read_text(encoding="utf-8"))
                saved = str(data.get("last_dir") or "")
                if saved and Path(saved).is_dir():
                    _last_dir_cache = saved
                    return saved
        except Exception:
            pass
        return ""


def _remember_path_dir(selected: str) -> None:
    global _last_dir_cache
    if not selected:
        return
    try:
        p = Path(selected)
        folder = str(p if p.is_dir() else p.parent)
        if not Path(folder).is_dir():
            return
        with _last_dir_lock:
            _last_dir_cache = folder
            pf = _prefs_file()
            pf.parent.mkdir(parents=True, exist_ok=True)
            pf.write_text(json.dumps({"last_dir": folder}, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass


def _format_bytes(size: int) -> str:
    if size < 1024:
        return f"{size} B"
    if size < 1024 * 1024:
        return f"{size / 1024:.1f} KB"
    if size < 1024 * 1024 * 1024:
        return f"{size / (1024 * 1024):.2f} MB"
    return f"{size / (1024 * 1024 * 1024):.2f} GB"


@bridge.expose
def ask_file(file_filter: str = ""):
    spec = _FILE_FILTERS.get((file_filter or "").strip().lower())
    initial_dir = _get_last_dir()
    window = bridge.get_window()
    if window is not None:
        try:
            dialog_type = getattr(webview, "FileDialog", None)
            open_mode = dialog_type.OPEN if dialog_type is not None else webview.OPEN_DIALOG
            kwargs = {}
            if initial_dir:
                kwargs["directory"] = initial_dir
            if spec:
                kwargs["file_types"] = spec["webview"]
            try:
                result = window.create_file_dialog(open_mode, **kwargs)
            except ValueError as ve:
                if "file_types" in kwargs:
                    _logger.warning("File filter rejected (%s), retrying without filter: %s", file_filter, ve)
                    kwargs.pop("file_types", None)
                    result = window.create_file_dialog(open_mode, **kwargs)
                else:
                    raise
            if result:
                chosen = str(result[0])
                _remember_path_dir(chosen)
                return chosen
            return ""
        except Exception as e:
            _logger.warning("Native file dialog failed, falling back to tkinter: %s", e)

    if threading.current_thread() is not threading.main_thread():
        return ""

    root = None
    try:
        root = tk.Tk()
        root.attributes("-topmost", True)
        root.withdraw()
        kwargs = {}
        if initial_dir:
            kwargs["initialdir"] = initial_dir
        if spec:
            kwargs["filetypes"] = spec["tk"]
        chosen = filedialog.askopenfilename(**kwargs)
        if chosen:
            _remember_path_dir(chosen)
        return chosen
    finally:
        if root is not None:
            try:
                root.destroy()
            except Exception:
                pass


@bridge.expose
def ask_files(file_filter: str = ""):
    """多选本地文件对话框，返回文件路径列表。"""
    spec = _FILE_FILTERS.get((file_filter or "").strip().lower())
    initial_dir = _get_last_dir()
    window = bridge.get_window()
    if window is not None:
        try:
            dialog_type = getattr(webview, "FileDialog", None)
            open_mode = dialog_type.OPEN if dialog_type is not None else webview.OPEN_DIALOG
            kwargs = {"allow_multiple": True}
            if initial_dir:
                kwargs["directory"] = initial_dir
            if spec:
                kwargs["file_types"] = spec["webview"]
            try:
                result = window.create_file_dialog(open_mode, **kwargs)
            except ValueError as ve:
                if "file_types" in kwargs:
                    _logger.warning("Multi-file filter rejected (%s), retrying without filter: %s", file_filter, ve)
                    kwargs.pop("file_types", None)
                    result = window.create_file_dialog(open_mode, **kwargs)
                else:
                    raise
            if result:
                chosen = [str(x) for x in result if str(x).strip()]
                if chosen:
                    _remember_path_dir(chosen[0])
                return chosen
            return []
        except Exception as e:
            _logger.warning("Native multi-file dialog failed, falling back to tkinter: %s", e)

    if threading.current_thread() is not threading.main_thread():
        return []

    root = None
    try:
        root = tk.Tk()
        root.attributes("-topmost", True)
        root.withdraw()
        kwargs = {}
        if initial_dir:
            kwargs["initialdir"] = initial_dir
        if spec:
            kwargs["filetypes"] = spec["tk"]
        chosen = filedialog.askopenfilenames(**kwargs)
        result_list = [str(x) for x in (chosen or ()) if str(x).strip()]
        if result_list:
            _remember_path_dir(result_list[0])
        return result_list
    finally:
        if root is not None:
            try:
                root.destroy()
            except Exception:
                pass


@bridge.expose
def ask_folder():
    initial_dir = _get_last_dir()
    window = bridge.get_window()
    if window is not None:
        try:
            dialog_type = getattr(webview, "FileDialog", None)
            folder_mode = dialog_type.FOLDER if dialog_type is not None else webview.FOLDER_DIALOG
            kwargs = {}
            if initial_dir:
                kwargs["directory"] = initial_dir
            result = window.create_file_dialog(folder_mode, **kwargs)
            if result:
                chosen = str(result[0])
                _remember_path_dir(chosen)
                return chosen
            return ""
        except Exception as e:
            _logger.warning("Native folder dialog failed, falling back to tkinter: %s", e)

    if threading.current_thread() is not threading.main_thread():
        return ""

    root = None
    try:
        root = tk.Tk()
        root.attributes("-topmost", True)
        root.withdraw()
        kwargs = {}
        if initial_dir:
            kwargs["initialdir"] = initial_dir
        chosen = filedialog.askdirectory(**kwargs)
        if chosen:
            _remember_path_dir(chosen)
        return chosen
    finally:
        if root is not None:
            try:
                root.destroy()
            except Exception:
                pass


@bridge.expose
def cancel_current_task():
    """向当前运行中的任务发送停止信号并终止活跃子进程。"""
    bridge.request_cancel()
    bridge.terminate_active_processes()
    bridge.update_terminal("[!] 已发送停止指令，正在安全中止当前任务...")
    return {"status": "success", "msg": "已发送停止指令"}


@bridge.expose
def inspect_path(path_str: str):
    """快速预检选定文件或文件夹的元数据（大小、PDF页数、加密状态、文件数）。"""
    raw = str(path_str or "").strip()
    if not raw:
        return {"status": "error", "msg": "路径为空", "data": None}
    try:
        p = Path(raw).resolve()
        if not p.exists():
            return {"status": "error", "msg": "路径不存在", "data": None}

        if p.is_file():
            size_bytes = p.stat().st_size
            ext = p.suffix.lower()
            info = {
                "kind": "file",
                "name": p.name,
                "ext": ext,
                "size_bytes": size_bytes,
                "size_text": _format_bytes(size_bytes),
                "pages": None,
                "encrypted": False,
                "needs_pass": False,
                "is_scanned_pdf": False,
            }
            if ext == ".pdf":
                try:
                    import fitz
                    with fitz.open(str(p)) as doc:
                        info["encrypted"] = bool(getattr(doc, "is_encrypted", False))
                        info["needs_pass"] = bool(getattr(doc, "needs_pass", False))
                        if not info["needs_pass"]:
                            info["pages"] = len(doc)
                            sample_n = min(3, len(doc))
                            if sample_n > 0:
                                has_img = False
                                total_chars = 0
                                for si in range(sample_n):
                                    sp = doc[si]
                                    total_chars += len((sp.get_text("text") or "").strip())
                                    if sp.get_images(full=False):
                                        has_img = True
                                info["is_scanned_pdf"] = has_img and (total_chars < 15 * sample_n)
                except Exception:
                    pass
            summary_parts = [ext.lstrip(".").upper() or "文件", info["size_text"]]
            if info["pages"] is not None:
                summary_parts.insert(1, f"{info['pages']} 页")
            if info["needs_pass"]:
                summary_parts.append("需打开密码")
            elif info["encrypted"]:
                summary_parts.append("含权限限制")
            elif info["is_scanned_pdf"]:
                summary_parts.append("扫描版 PDF")
            info["summary"] = " · ".join(summary_parts)
            return {"status": "success", "msg": "", "data": info}

        if p.is_dir():
            pdf_cnt = word_cnt = excel_cnt = img_cnt = total_files = 0
            img_exts = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff"}
            for item in p.iterdir():
                if not item.is_file() or item.name.startswith("~$"):
                    continue
                total_files += 1
                s = item.suffix.lower()
                if s == ".pdf":
                    pdf_cnt += 1
                elif s in (".doc", ".docx"):
                    word_cnt += 1
                elif s in (".xls", ".xlsx"):
                    excel_cnt += 1
                elif s in img_exts:
                    img_cnt += 1
            parts = [f"文件夹 · 当前层 {total_files} 个文件"]
            if pdf_cnt:
                parts.append(f"PDF {pdf_cnt}")
            if word_cnt:
                parts.append(f"Word {word_cnt}")
            if excel_cnt:
                parts.append(f"Excel {excel_cnt}")
            if img_cnt:
                parts.append(f"图片 {img_cnt}")
            return {
                "status": "success",
                "msg": "",
                "data": {
                    "kind": "dir",
                    "name": p.name,
                    "total_files": total_files,
                    "pdf_count": pdf_cnt,
                    "word_count": word_cnt,
                    "excel_count": excel_cnt,
                    "image_count": img_cnt,
                    "summary": " · ".join(parts),
                },
            }

        return {"status": "error", "msg": "不支持的路径类型", "data": None}
    except Exception as e:
        return {"status": "error", "msg": str(e), "data": None}


@bridge.expose
def render_pdf_thumbnails(path_str: str, start_page: int = 1, limit: int = 24, thumb_width: int = 180):
    """分页按需渲染 PDF 缩略图（低清 JPEG Base64），防止超大文档内存占用过高。"""
    import base64
    import io
    from PIL import Image

    raw = str(path_str or "").strip()
    if not raw:
        return {"status": "error", "msg": "请先选择 PDF 文件", "data": None}
    try:
        p = Path(raw).resolve()
        if not p.is_file() or p.suffix.lower() != ".pdf":
            return {"status": "error", "msg": "缩略图预览仅支持单个 PDF 文件", "data": None}
        start_p = max(1, int(start_page or 1))
        lim = max(1, min(36, int(limit or 24)))
        tw = max(80, min(320, int(thumb_width or 180)))

        import fitz
        with _thumb_lock:
            with fitz.open(str(p)) as doc:
                if getattr(doc, "needs_pass", False):
                    return {"status": "error", "msg": "PDF 受打开密码保护，无法预览缩略图", "data": None}
                total_pages = len(doc)
                if total_pages == 0:
                    return {"status": "error", "msg": "PDF 不包含任何页面", "data": None}
                start_p = min(start_p, total_pages)
                end_p = min(total_pages, start_p + lim - 1)
                thumbs = []
                for pno in range(start_p, end_p + 1):
                    page = doc[pno - 1]
                    pw = max(1.0, float(page.rect.width))
                    scale = tw / pw
                    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                    with Image.frombytes("RGB", (pix.width, pix.height), pix.samples) as im:
                        buf = io.BytesIO()
                        im.save(buf, format="JPEG", quality=72)
                        b64 = base64.b64encode(buf.getvalue()).decode("ascii")
                    thumbs.append({
                        "page": pno,
                        "width": pix.width,
                        "height": pix.height,
                        "data_url": f"data:image/jpeg;base64,{b64}",
                    })
        return {
            "status": "success",
            "msg": "",
            "data": {
                "total_pages": total_pages,
                "start_page": start_p,
                "end_page": end_p,
                "thumbnails": thumbs,
            },
        }
    except Exception as exc:
        return {"status": "error", "msg": f"缩略图渲染失败: {exc}", "data": None}


@bridge.expose
def open_path(path_str: str):
    """在系统资源管理器中打开目录或定位目标文件。"""
    if not str(path_str or "").strip():
        return {"status": "error", "msg": "路径为空，无法打开"}

    target = Path(str(path_str).strip()).resolve()
    if not target.exists():
        if target.parent.exists():
            target = target.parent
        else:
            return {"status": "error", "msg": f"路径不存在: {target}"}

    try:
        if sys.platform == "win32":
            if target.is_file():
                # 使用原始未打补丁的 Popen + 显式引号，避免路径含逗号或与 OCR 子进程补丁冲突
                _ORIGINAL_POPEN(f'explorer /select,"{target}"')
            else:
                os.startfile(str(target))
        elif sys.platform == "darwin":
            _ORIGINAL_POPEN(["open", "-R", str(target)] if target.is_file() else ["open", str(target)])
        else:
            _ORIGINAL_POPEN(["xdg-open", str(target.parent if target.is_file() else target)])
        return {"status": "success", "msg": f"已打开: {target.name}", "data": str(target)}
    except Exception as e:
        return {"status": "error", "msg": f"打开路径失败: {e}"}


@bridge.expose
def get_system_status():
    """检测本地运行组件实时健康状态，供运行概览展示。"""
    base_dir = _get_base_dir()

    bundled_gs = base_dir / "Ghostscript" / "bin" / "gswin64c.exe"
    gs_ok = bundled_gs.exists() or bool(shutil.which("gswin64c"))

    fitz_ok = importlib.util.find_spec("fitz") is not None
    poppler_dir = base_dir / "poppler_bin"
    poppler_ok = poppler_dir.exists() and poppler_dir.is_dir()

    tess_candidates = [
        base_dir / "runtime" / "Tesseract" / "tesseract.exe",
        base_dir / "runtime" / "Tesseract" / "bin" / "tesseract.exe",
        base_dir / "Tesseract" / "tesseract.exe",
    ]
    which_tess = shutil.which("tesseract")
    tess_exe_ok = any(p.exists() for p in tess_candidates) or bool(which_tess)
    tessdata_candidates = [
        base_dir / "runtime" / "Tesseract" / "tessdata",
        base_dir / "runtime" / "Tesseract" / "share" / "tessdata",
        base_dir / "Tesseract" / "tessdata",
    ]
    env_tessdata = os.environ.get("TESSDATA_PREFIX")
    if env_tessdata:
        tessdata_candidates.append(Path(env_tessdata))
    if which_tess:
        tess_parent = Path(which_tess).resolve().parent
        tessdata_candidates.extend([tess_parent / "tessdata", tess_parent.parent / "tessdata"])
    tessdata_ok = any(
        d.is_dir() and (d / "chi_sim.traineddata").exists() and (d / "eng.traineddata").exists()
        for d in tessdata_candidates
    )
    ocr_ok = tess_exe_ok and tessdata_ok

    office_ok = False
    if sys.platform == "win32" and importlib.util.find_spec("win32com") is not None:
        try:
            import winreg
            import com_office
            for prog_id in (com_office.WORD_PROG_IDS + com_office.EXCEL_PROG_IDS):
                try:
                    with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id):
                        office_ok = True
                        break
                except OSError:
                    continue
        except Exception:
            office_ok = True

    onnx_ok = importlib.util.find_spec("onnxruntime") is not None
    rapidocr_v3_spec = importlib.util.find_spec("rapidocr")
    rapidocr_v3_ok = False
    if onnx_ok and rapidocr_v3_spec is not None and rapidocr_v3_spec.origin:
        models_dir = Path(rapidocr_v3_spec.origin).resolve().parent / "models"
        custom_dir = base_dir / "runtime" / "rapidocr_models"
        has_v6 = (models_dir / "PP-OCRv6_det_small.onnx").is_file() and (models_dir / "PP-OCRv6_rec_small.onnx").is_file()
        has_v5 = (models_dir / "ch_PP-OCRv5_det_mobile.onnx").is_file() and (models_dir / "ch_PP-OCRv5_rec_mobile.onnx").is_file()
        has_custom = custom_dir.is_dir() and any(custom_dir.glob("*det*.onnx")) and any(custom_dir.glob("*rec*.onnx"))
        rapidocr_v3_ok = has_v6 or has_v5 or has_custom
    rapidocr_legacy_ok = onnx_ok and importlib.util.find_spec("rapidocr_onnxruntime") is not None
    rapidocr_ok = rapidocr_v3_ok or rapidocr_legacy_ok
    rapid_tag = "RapidOCR PP-OCRv5/v6" if rapidocr_v3_ok else "RapidOCR PP-OCRv4"

    log_dir = _get_writable_log_dir()

    return {
        "status": "success",
        "msg": "",
        "data": {
            "version": APP_VERSION,
            "log_dir": str(log_dir),
            "runtimes": {
                "office": {
                    "ok": office_ok,
                    "detail": "Word / Excel 原生 COM 接口可用" if office_ok else "仅限 Windows Office 环境",
                },
                "ghostscript": {
                    "ok": gs_ok,
                    "detail": "内置 Ghostscript 已就绪" if bundled_gs.exists() else ("系统 Ghostscript 可用" if gs_ok else "未检测到 Ghostscript"),
                },
                "pymupdf": {
                    "ok": fitz_ok,
                    "detail": "PyMuPDF + Poppler 已就绪" if (fitz_ok and poppler_ok) else ("PyMuPDF 已就绪" if fitz_ok else "缺少 PyMuPDF"),
                },
                "ocr": {
                    "ok": rapidocr_ok or ocr_ok,
                    "detail": (
                        f"{rapid_tag} (多进程) + Tesseract 双引擎就绪"
                        if (rapidocr_ok and ocr_ok)
                        else (
                            f"{rapid_tag} (多进程) 引擎就绪"
                            if rapidocr_ok
                            else ("仅 Tesseract 引擎就绪" if ocr_ok else "缺少本地 OCR 引擎")
                        )
                    ),
                },
            },
        },
    }


_system_fonts_cache: dict | None = None
_system_fonts_lock = threading.Lock()

_COMMON_CN_FONTS = (
    "宋体",
    "黑体",
    "微软雅黑",
    "仿宋",
    "楷体",
    "仿宋_GB2312",
    "楷体_GB2312",
    "等线",
    "新宋体",
    "方正小标宋简体",
    "方正仿宋_GBK",
    "方正黑体_GBK",
    "方正楷体_GBK",
    "华文中宋",
    "华文宋体",
    "华文仿宋",
    "华文楷体",
    "华文黑体",
    "思源黑体 CN",
    "思源宋体 CN",
)

_COMMON_EN_FONTS = (
    "Times New Roman",
    "Arial",
    "Calibri",
    "Cambria",
    "Segoe UI",
    "Consolas",
    "Helvetica",
    "Verdana",
    "Georgia",
    "Tahoma",
    "Courier New",
    "SimSun",
    "Microsoft YaHei",
)


_win_gdi_state: tuple | None = None
_win_gdi_lock = threading.Lock()


def _get_win_gdi_font_enumerator():
    """惰性初始化独立的 user32/gdi32 WinDLL 句柄与固定 ctypes 结构，避免并发修改全局 windll.argtypes 竞态。"""
    global _win_gdi_state
    with _win_gdi_lock:
        if _win_gdi_state is not None:
            return _win_gdi_state
        import ctypes
        from ctypes import wintypes

        class _LOGFONTW(ctypes.Structure):
            _fields_ = [
                ("lfHeight", wintypes.LONG),
                ("lfWidth", wintypes.LONG),
                ("lfEscapement", wintypes.LONG),
                ("lfOrientation", wintypes.LONG),
                ("lfWeight", wintypes.LONG),
                ("lfItalic", wintypes.BYTE),
                ("lfUnderline", wintypes.BYTE),
                ("lfStrikeOut", wintypes.BYTE),
                ("lfCharSet", wintypes.BYTE),
                ("lfOutPrecision", wintypes.BYTE),
                ("lfClipPrecision", wintypes.BYTE),
                ("lfQuality", wintypes.BYTE),
                ("lfPitchAndFamily", wintypes.BYTE),
                ("lfFaceName", wintypes.WCHAR * 32),
            ]

        font_enum_proc_w = ctypes.WINFUNCTYPE(
            ctypes.c_int,
            ctypes.POINTER(_LOGFONTW),
            ctypes.c_void_p,
            wintypes.DWORD,
            wintypes.LPARAM,
        )
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        gdi32 = ctypes.WinDLL("gdi32", use_last_error=True)
        user32.GetDC.argtypes = [wintypes.HWND]
        user32.GetDC.restype = wintypes.HDC
        user32.ReleaseDC.argtypes = [wintypes.HWND, wintypes.HDC]
        user32.ReleaseDC.restype = ctypes.c_int
        gdi32.EnumFontFamiliesExW.argtypes = [
            wintypes.HDC,
            ctypes.POINTER(_LOGFONTW),
            font_enum_proc_w,
            wintypes.LPARAM,
            wintypes.DWORD,
        ]
        gdi32.EnumFontFamiliesExW.restype = ctypes.c_int
        _win_gdi_state = (ctypes, _LOGFONTW, font_enum_proc_w, user32, gdi32)
        return _win_gdi_state


def _enumerate_windows_font_families() -> list[str]:
    if sys.platform != "win32":
        return []
    ctypes, logfont_cls, font_enum_proc_w, user32, gdi32 = _get_win_gdi_font_enumerator()

    names: set[str] = set()

    def _callback(lf_ptr, _tm_ptr, _font_type, _lparam):
        try:
            name = (lf_ptr.contents.lfFaceName or "").strip()
            if name and not name.startswith("@"):
                names.add(name)
        except Exception:
            pass
        return 1

    hdc = user32.GetDC(None)
    if not hdc:
        return []
    try:
        lf = logfont_cls()
        lf.lfCharSet = 1  # DEFAULT_CHARSET
        cb = font_enum_proc_w(_callback)
        gdi32.EnumFontFamiliesExW(hdc, ctypes.byref(lf), cb, 0, 0)
    finally:
        user32.ReleaseDC(None, hdc)
    return sorted(names, key=lambda s: s.lower())


@bridge.expose
def get_system_fonts() -> dict:
    """枚举本机已安装的中/西文字体家族，供 Word 排版下拉选择框使用。"""
    global _system_fonts_cache
    with _system_fonts_lock:
        if _system_fonts_cache is not None:
            return {
                "status": "success",
                "msg": "ok",
                "data": _system_fonts_cache,
            }

        enum_ok = True
        try:
            all_names = _enumerate_windows_font_families()
        except Exception as exc:
            _logger.warning("枚举系统字体失败，将回退至内置常用字体列表: %s", exc)
            all_names = []
            enum_ok = False

        def _has_cjk(text: str) -> bool:
            return any("\u4e00" <= ch <= "\u9fff" for ch in text)

        cn_rank = {name: i for i, name in enumerate(_COMMON_CN_FONTS)}
        en_rank = {name.lower(): i for i, name in enumerate(_COMMON_EN_FONTS)}

        installed_cn = sorted(
            [n for n in all_names if _has_cjk(n)],
            key=lambda n: (cn_rank.get(n, 10000), n),
        )
        installed_en = sorted(
            [n for n in all_names if not _has_cjk(n)],
            key=lambda n: (en_rank.get(n.lower(), 10000), n.lower()),
        )

        payload = {
            "installed_cn": installed_cn,
            "installed_en": installed_en,
            "common_cn": list(_COMMON_CN_FONTS),
            "common_en": list(_COMMON_EN_FONTS),
        }
        # 仅在枚举未发生异常（且 Windows 下确实拿到字体或非 Windows）时写入缓存，防止瞬时异常永久毒化缓存
        if enum_ok and (sys.platform != "win32" or bool(all_names)):
            _system_fonts_cache = payload
        return {
            "status": "success",
            "msg": f"已加载本机字体（中文 {len(installed_cn)} 款，西文 {len(installed_en)} 款）",
            "data": payload,
        }


_com_lock = threading.Lock()
_import_lock = threading.Lock()
_thumb_lock = threading.Lock()
_global_task_lock = threading.Lock()
_run_state_lock = threading.Lock()
_active_run_tasks = 0

COM_TASKS = {
    "run_word_split",
    "get_word_outline",
    "run_word_merge",
    "run_word_format",
    "run_word2pdf",
    "run_compress",
    "run_rm_blank",
    "run_pipeline",
}

EXCLUSIVE_TASKS = {
    "preview_pdf_blank_pages",
}

RAW_RETURN_TASKS = {
    "ask_file",
    "ask_files",
    "ask_folder",
}


def _resolve_exposed_function(func_name: str):
    func = bridge._exposed_functions.get(func_name)
    if func is not None:
        return func
    module_name = LAZY_MODULE_MAP.get(func_name)
    if not module_name:
        return None
    with _import_lock:
        func = bridge._exposed_functions.get(func_name)
        if func is not None:
            return func
        _logger.info("Lazy-loading module %s for %s", module_name, func_name)
        importlib.import_module(module_name)
        return bridge._exposed_functions.get(func_name)


class AppApi:
    def invoke(self, func_name: str, args=None, kwargs=None):
        args = args or []
        kwargs = kwargs or {}

        try:
            func = _resolve_exposed_function(func_name)
        except Exception as e:
            _logger.exception("Failed to load module for %s: %s", func_name, e)
            return {
                "status": "error",
                "msg": f"模块加载失败 ({func_name}): {e}",
                "data": None,
            }

        if func is None:
            return {
                "status": "error",
                "msg": f"未找到接口: {func_name}",
                "data": None,
            }

        if func_name in RAW_RETURN_TASKS:
            return self._run_raw_function(func_name, func, *args, **kwargs)

        return self._execute_with_guard(func_name, func, *args, **kwargs)

    @staticmethod
    def _run_raw_function(func_name, func, *args, **kwargs):
        need_com = func_name in COM_TASKS
        com_initialized = False

        try:
            if need_com:
                pythoncom.CoInitialize()
                com_initialized = True

            return func(*args, **kwargs)

        except Exception as e:
            _logger.exception("Raw API task %s failed: %s", func_name, e)
            traceback.print_exc()
            return [] if func_name == "ask_files" else ""

        finally:
            if com_initialized:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
            gc.collect()

    @staticmethod
    def _normalize_result(res):
        if isinstance(res, dict):
            res.setdefault("status", "success")
            res.setdefault("msg", "")
            res.setdefault("data", None)
            return res

        return {
            "status": "success",
            "msg": "",
            "data": res,
        }

    @staticmethod
    def _run_function(func_name, func, *args, **kwargs):
        global _active_run_tasks
        need_com = func_name in COM_TASKS
        is_long_task = func_name.startswith("run_") or func_name in EXCLUSIVE_TASKS
        com_initialized = False
        acquired_global = False

        try:
            _logger.info("Starting API task: %s", func_name)
            if is_long_task:
                acquired_global = _global_task_lock.acquire(blocking=False)
                if not acquired_global:
                    return {
                        "status": "error",
                        "msg": "当前已有任务正在运行，请等待完成或先点击「停止任务」",
                        "data": None,
                    }
                should_init_progress = False
                with _run_state_lock:
                    if _active_run_tasks == 0:
                        bridge.reset_cancel()
                        should_init_progress = True
                    _active_run_tasks += 1
                if should_init_progress:
                    bridge.update_progress(0, 100, "引擎启动中...")

            if need_com:
                pythoncom.CoInitialize()
                com_initialized = True

            result = func(*args, **kwargs)
            normalized = AppApi._normalize_result(result)
            _logger.info("Finished API task: %s -> status=%s msg=%s", func_name, normalized.get("status"), normalized.get("msg"))
            return normalized

        except Exception as e:
            _logger.exception("API task %s raised exception: %s", func_name, e)
            traceback.print_exc()
            return {
                "status": "error",
                "msg": str(e),
                "data": None,
            }

        finally:
            if is_long_task and acquired_global:
                should_clear_progress = False
                with _run_state_lock:
                    _active_run_tasks = max(0, _active_run_tasks - 1)
                    if _active_run_tasks == 0:
                        bridge.reset_cancel()
                        should_clear_progress = True
                if should_clear_progress:
                    bridge.update_progress(0, 0, "")
                _global_task_lock.release()
            if com_initialized:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
            gc.collect()

    @staticmethod
    def _execute_with_guard(func_name, func, *args, **kwargs):
        if func_name in COM_TASKS:
            if func_name == "get_word_outline":
                if not _com_lock.acquire(blocking=False):
                    return {
                        "status": "error",
                        "msg": "当前已有 Office 任务正在运行，请等待完成后再分析大纲",
                        "data": None,
                    }
                try:
                    return AppApi._run_function(func_name, func, *args, **kwargs)
                finally:
                    _com_lock.release()
            with _com_lock:
                return AppApi._run_function(func_name, func, *args, **kwargs)

        return AppApi._run_function(func_name, func, *args, **kwargs)
