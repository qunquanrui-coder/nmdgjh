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

if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).resolve().parent
else:
    BASE_DIR = Path(__file__).resolve().parent


def _unblock_local_binaries(roots=None) -> None:
    """
    在导入 pywebview / pythonnet / clr_loader 之前，自动清除本地 .dll/.pyd/.exe
    上的 Windows Mark-of-the-Web (Zone.Identifier) 锁定标记，防止 .NET Framework
    因 loadFromRemoteSources 限制拒绝加载 Python.Runtime.dll。
    """
    if sys.platform != "win32":
        return
    if roots is None:
        raw_roots = [BASE_DIR]
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            raw_roots.append(Path(meipass))
    else:
        raw_roots = [Path(r) for r in roots]

    # 去重并过滤已被父目录包含的子目录（例如 _MEIPASS 通常位于 BASE_DIR/_internal 下）
    resolved_roots = []
    for r in raw_roots:
        if not r.exists():
            continue
        try:
            rp = r.resolve()
        except Exception:
            rp = r
        resolved_roots.append(rp)
    resolved_roots.sort(key=lambda p: len(p.parts))

    dedup_roots = []
    for rp in resolved_roots:
        if any(rp == existing or rp.is_relative_to(existing) for existing in dedup_roots):
            continue
        dedup_roots.append(rp)

    target_exts = {".dll", ".pyd", ".exe"}
    skip_dir_names = {"web", "logs", "tessdata", "__pycache__", ".git", "tests"}
    for root in dedup_roots:
        try:
            for dirpath, dirnames, filenames in os.walk(root):
                dirnames[:] = [d for d in dirnames if d.lower() not in skip_dir_names]
                for fname in filenames:
                    if os.path.splitext(fname)[1].lower() not in target_exts:
                        continue
                    ads_path = f"{os.path.join(dirpath, fname)}:Zone.Identifier"
                    try:
                        if os.path.exists(ads_path):
                            os.remove(ads_path)
                    except OSError:
                        pass
        except OSError:
            pass


def _resolve_writable_log_dir() -> Path:
    """优先使用 BASE_DIR/logs；若安装目录只读（如 Program Files），自动回退到 %LOCALAPPDATA%\\QuanMoDoc\\logs。"""
    candidates = [BASE_DIR / "logs"]
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
        candidates.append(Path(local_app) / "QuanMoDoc" / "logs")
    else:
        candidates.append(Path.home() / ".quanmodoc" / "logs")

    for cand in candidates:
        try:
            cand.mkdir(parents=True, exist_ok=True)
            probe = cand / ".write_probe"
            probe.write_text("ok", encoding="utf-8")
            probe.unlink(missing_ok=True)
            return cand
        except OSError:
            continue
    return candidates[-1]


WEB_DIR = BASE_DIR / "web"
INDEX_FILE = WEB_DIR / "index.html"
LOG_DIR = BASE_DIR / "logs"
LOG_FILE = LOG_DIR / "app.log"


def setup_logging() -> None:
    global LOG_DIR, LOG_FILE
    try:
        LOG_DIR = _resolve_writable_log_dir()
        LOG_FILE = LOG_DIR / "app.log"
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


def log_exception(exc_type, exc_value, exc_traceback):
    try:
        err_text = "".join(traceback.format_exception(exc_type, exc_value, exc_traceback))
        logging.critical("Uncaught exception:\n%s", err_text)
        crash_dir = _resolve_writable_log_dir()
        with open(crash_dir / "crash_log.txt", "a", encoding="utf-8") as f:
            f.write(f"\n=== [{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] ===\n")
            f.write(err_text)
    except Exception:
        pass

    sys.__excepthook__(exc_type, exc_value, exc_traceback)


def ensure_frontend_assets() -> None:
    if not WEB_DIR.exists():
        raise FileNotFoundError(f"web 前端资源目录不存在: {WEB_DIR}")

    if not INDEX_FILE.exists():
        raise FileNotFoundError(f"web/index.html 不存在: {INDEX_FILE}")


def _bind_drag_and_drop(window, bridge_mod, app_api_mod) -> None:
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
                    app_api_mod._remember_path_dir(paths[0])
                    bridge_mod.call_frontend("handle_dropped_paths", paths)
                else:
                    bridge_mod.call_frontend("hide_drop_overlay")
            except Exception as err:
                logging.getLogger("main").warning("Drag-drop handler error: %s", err)
                bridge_mod.call_frontend("hide_drop_overlay")

        # stop_propagation=False，确保前端 drag/drop 视觉遮罩状态始终可同步清理
        window.dom.document.events.dragenter += DOMEventHandler(on_drag, True, False)
        window.dom.document.events.dragover += DOMEventHandler(on_drag, True, False)
        window.dom.document.events.drop += DOMEventHandler(on_drop, True, False)
    except Exception as e:
        logging.getLogger("main").info("Drag-drop binding skipped: %s", e)


def _make_shutdown_handler(bridge_mod):
    def _on_close():
        bridge_mod.set_window(None)
        bridge_mod.request_cancel()
        bridge_mod.terminate_active_processes()
        gc.collect()
    return _on_close


def start_app() -> None:
    # 仅在主进程执行解除 MOTW 锁定、日志初始化与 GUI 模块导入，避免 spawned 多进程子工作进程重复执行
    _unblock_local_binaries()
    setup_logging()
    sys.excepthook = log_exception

    import webview
    import bridge  # 项目根目录下桥接模块
    import app_api  # 核心模块由 app_api 按需延迟加载，大幅加快冷启动速度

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
    on_close = _make_shutdown_handler(bridge)
    window.events.loaded += lambda: _bind_drag_and_drop(window, bridge, app_api)
    if hasattr(window.events, "closing"):
        window.events.closing += on_close
    window.events.closed += on_close

    webview.start(debug=False, http_server=True)


if __name__ == "__main__":
    # 必须在任何主进程初始化前第一时间调用，确保冻结 EXE 派生 OCR/解密子进程时立刻接管退出
    multiprocessing.freeze_support()
    start_app()
