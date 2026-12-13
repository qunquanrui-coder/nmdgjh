# -*- coding: utf-8 -*-

import os
import sys
import gc
import logging
from logging.handlers import RotatingFileHandler
import traceback
import multiprocessing
from datetime import datetime
from pathlib import Path

import webview
import bridge  # 项目根目录下桥接模块
import app_api  # 核心模块由 app_api 按需延迟加载，大幅加快冷启动速度


if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).resolve().parent
else:
    BASE_DIR = Path(__file__).resolve().parent

WEB_DIR = BASE_DIR / "web"
INDEX_FILE = WEB_DIR / "index.html"
LOG_DIR = BASE_DIR / "logs"
LOG_FILE = LOG_DIR / "app.log"


def setup_logging() -> None:
    try:
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        root_logger = logging.getLogger()
        if not root_logger.handlers:
            root_logger.setLevel(logging.INFO)
            fmt = logging.Formatter(
                "%(asctime)s [%(levelname)s] [%(name)s] %(message)s",
                datefmt="%Y-%m-%d %H:%M:%S",
            )
            fh = RotatingFileHandler(
                LOG_FILE,
                maxBytes=5 * 1024 * 1024,
                backupCount=3,
                encoding="utf-8",
            )
            fh.setFormatter(fmt)
            root_logger.addHandler(fh)
    except Exception:
        pass


setup_logging()


def log_exception(exc_type, exc_value, exc_traceback):
    try:
        err_text = "".join(traceback.format_exception(exc_type, exc_value, exc_traceback))
        logging.critical("Uncaught exception:\n%s", err_text)
        with open(BASE_DIR / "crash_log.txt", "a", encoding="utf-8") as f:
            f.write(f"\n=== [{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] ===\n")
            f.write(err_text)
    except Exception:
        pass

    sys.__excepthook__(exc_type, exc_value, exc_traceback)


sys.excepthook = log_exception


def ensure_frontend_assets() -> None:
    if not WEB_DIR.exists():
        raise FileNotFoundError(f"web 前端资源目录不存在: {WEB_DIR}")

    if not INDEX_FILE.exists():
        raise FileNotFoundError(f"web/index.html 不存在: {INDEX_FILE}")


def _bind_drag_and_drop(window) -> None:
    """绑定 pywebview 原生文件/文件夹拖拽，拿到真实本地路径回传给前端。"""
    try:
        from webview.dom import DOMEventHandler

        def on_drag(e):
            pass

        def on_drop(e):
            try:
                files = (e or {}).get("dataTransfer", {}).get("files") or []
                paths = [f.get("pywebviewFullPath") for f in files if isinstance(f, dict) and f.get("pywebviewFullPath")]
                if paths:
                    app_api._remember_path_dir(paths[0])
                    bridge.call_frontend("handle_dropped_paths", paths)
                else:
                    bridge.call_frontend("hide_drop_overlay")
            except Exception as err:
                logging.getLogger("main").warning("Drag-drop handler error: %s", err)
                bridge.call_frontend("hide_drop_overlay")

        # stop_propagation=False，确保前端 drag/drop 视觉遮罩状态始终可同步清理
        window.dom.document.events.dragenter += DOMEventHandler(on_drag, True, False)
        window.dom.document.events.dragover += DOMEventHandler(on_drag, True, False)
        window.dom.document.events.drop += DOMEventHandler(on_drop, True, False)
    except Exception as e:
        logging.getLogger("main").info("Drag-drop binding skipped: %s", e)


def on_window_closed():
    bridge.set_window(None)
    bridge.request_cancel()
    bridge.terminate_active_processes()
    gc.collect()


def start_app() -> None:
    ensure_frontend_assets()

    # 固定工作目录到 exe 所在目录，避免从别的路径启动时找不到资源
    os.chdir(BASE_DIR)

    api = app_api.AppApi()

    window = webview.create_window(
        title="泉墨工坊 · QuanMoDoc",
        url=str(INDEX_FILE.resolve()),
        js_api=api,
        width=1280,
        height=850,
        min_size=(1120, 760),
        resizable=True,
        text_select=True,
    )

    bridge.set_window(window)
    window.events.loaded += lambda: _bind_drag_and_drop(window)
    window.events.closed += on_window_closed

    webview.start(debug=False, http_server=True)


if __name__ == "__main__":
    multiprocessing.freeze_support()
    start_app()
