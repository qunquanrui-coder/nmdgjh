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

APP_VERSION = "2.3.1"

# 按接口名延迟加载对应核心模块，避免应用启动时一次性导入全部重型库
LAZY_MODULE_MAP = {
    "run_rm_blank": "core_blank_page",
    "run_pdf2word": "core_pdf2word",
    "run_split": "core_split",
    "handle_file_selection": "core_word_split",
    "get_word_outline": "core_word_split",
    "run_word_split": "core_word_split",
    "run_word_merge": "core_word_merge",
    "run_unlock": "core_unlock",
    "run_compress": "core_compress",
    "run_img2pdf": "core_img2pdf",
    "run_word2pdf": "core_word2pdf",
    "run_pdf2img": "core_pdf2img",
    "run_invoice": "core_invoice",
    "run_diff": "core_diff",
    "run_ocr": "core_ocr",
    "run_pdf_cleaner": "core_pdf_cleaner",
    "run_pdf_replace": "core_pdf_replace",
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
        "webview": ("Word / PDF 文档 (*.docx;*.doc;*.pdf)", "PDF 文档 (*.pdf)", "Word 文档 (*.docx;*.doc)", "所有文件 (*.*)"),
        "tk": [("Word / PDF 文档", "*.docx *.doc *.pdf"), ("PDF 文档", "*.pdf"), ("Word 文档", "*.docx *.doc"), ("所有文件", "*.*")],
    },
    "office": {
        "webview": ("Office 文档 (*.docx;*.doc;*.xlsx;*.xls)", "Word 文档 (*.docx;*.doc)", "Excel 工作簿 (*.xlsx;*.xls)", "所有文件 (*.*)"),
        "tk": [("Office 文档", "*.docx *.doc *.xlsx *.xls"), ("Word 文档", "*.docx *.doc"), ("Excel 工作簿", "*.xlsx *.xls"), ("所有文件", "*.*")],
    },
    "diff": {
        "webview": ("Word / Excel 文档 (*.docx;*.xlsx)", "所有文件 (*.*)"),
        "tk": [("Word / Excel 文档", "*.docx *.xlsx"), ("所有文件", "*.*")],
    },
    "pdf_or_image": {
        "webview": ("PDF 或图片 (*.pdf;*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff;*.webp)", "PDF 文档 (*.pdf)", "图片文件 (*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff;*.webp)", "所有文件 (*.*)"),
        "tk": [("PDF 或图片", "*.pdf *.jpg *.jpeg *.png *.bmp *.tif *.tiff *.webp"), ("PDF 文档", "*.pdf"), ("图片文件", "*.jpg *.jpeg *.png *.bmp *.tif *.tiff *.webp"), ("所有文件", "*.*")],
    },
}

_last_dir_lock = threading.Lock()
_last_dir_cache: str = ""


def _get_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _prefs_file() -> Path:
    return _get_base_dir() / "logs" / "user_state.json"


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
            result = window.create_file_dialog(open_mode, **kwargs)
            if result:
                chosen = str(result[0])
                _remember_path_dir(chosen)
                return chosen
            return ""
        except Exception as e:
            _logger.warning("Native file dialog failed, falling back to tkinter: %s", e)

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
            }
            if ext == ".pdf":
                try:
                    import fitz
                    with fitz.open(str(p)) as doc:
                        info["encrypted"] = bool(getattr(doc, "is_encrypted", False))
                        info["needs_pass"] = bool(getattr(doc, "needs_pass", False))
                        if not info["needs_pass"]:
                            info["pages"] = len(doc)
                except Exception:
                    pass
            summary_parts = [ext.lstrip(".").upper() or "文件", info["size_text"]]
            if info["pages"] is not None:
                summary_parts.insert(1, f"{info['pages']} 页")
            if info["needs_pass"]:
                summary_parts.append("需打开密码")
            elif info["encrypted"]:
                summary_parts.append("含权限限制")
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

    office_ok = sys.platform == "win32" and importlib.util.find_spec("win32com") is not None
    rapidocr_ok = importlib.util.find_spec("rapidocr_onnxruntime") is not None

    log_dir = base_dir / "logs"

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
                        "RapidOCR AI (PP-OCRv4) + Tesseract 双引擎就绪"
                        if (rapidocr_ok and ocr_ok)
                        else (
                            "RapidOCR AI (PP-OCRv4) 引擎就绪"
                            if rapidocr_ok
                            else ("仅 Tesseract 引擎就绪" if ocr_ok else "缺少本地 OCR 引擎")
                        )
                    ),
                },
            },
        },
    }


_com_lock = threading.Lock()
_import_lock = threading.Lock()
_run_state_lock = threading.Lock()
_active_run_tasks = 0

COM_TASKS = {
    "run_word_split",
    "get_word_outline",
    "run_word_merge",
    "run_word2pdf",
    "run_compress",
    "run_rm_blank",
}

RAW_RETURN_TASKS = {
    "ask_file",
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
            return ""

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
        is_long_task = func_name.startswith("run_")
        com_initialized = False

        try:
            _logger.info("Starting API task: %s", func_name)
            if is_long_task:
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
            if is_long_task:
                should_clear_progress = False
                with _run_state_lock:
                    _active_run_tasks = max(0, _active_run_tasks - 1)
                    if _active_run_tasks == 0:
                        should_clear_progress = True
                if should_clear_progress:
                    bridge.update_progress(0, 0, "")
            if com_initialized:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
            gc.collect()

    @staticmethod
    def _execute_with_guard(func_name, func, *args, **kwargs):
        if func_name in COM_TASKS:
            with _com_lock:
                return AppApi._run_function(func_name, func, *args, **kwargs)

        return AppApi._run_function(func_name, func, *args, **kwargs)
