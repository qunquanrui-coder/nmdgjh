# -*- coding: utf-8 -*-

from __future__ import annotations

import json
import logging
import threading
from typing import Any, Callable, Dict, Optional, Set

_logger = logging.getLogger("bridge")

_exposed_functions: Dict[str, Callable[..., Any]] = {}

_window = None
_window_lock = threading.Lock()

_cancel_event = threading.Event()
_active_processes: Set[Any] = set()
_proc_lock = threading.Lock()


def expose(func: Optional[Callable[..., Any]] = None, name: Optional[str] = None):
    def decorator(f: Callable[..., Any]):
        exposed_name = name or f.__name__
        _exposed_functions[exposed_name] = f
        return f

    if func is not None and callable(func):
        return decorator(func)

    return decorator


def set_window(window) -> None:
    global _window
    with _window_lock:
        _window = window


def get_window():
    with _window_lock:
        return _window


def reset_cancel() -> None:
    _cancel_event.clear()


def request_cancel() -> None:
    _cancel_event.set()


def is_cancelled() -> bool:
    return _cancel_event.is_set()


def register_process(proc: Any) -> None:
    if proc is None:
        return
    with _proc_lock:
        _active_processes.add(proc)


def unregister_process(proc: Any) -> None:
    if proc is None:
        return
    with _proc_lock:
        _active_processes.discard(proc)


def terminate_active_processes() -> None:
    with _proc_lock:
        procs = list(_active_processes)
        _active_processes.clear()
    for proc in procs:
        try:
            if hasattr(proc, "poll"):
                if proc.poll() is None:
                    proc.terminate()
            elif hasattr(proc, "is_alive"):
                if proc.is_alive():
                    proc.terminate()
        except Exception:
            pass


def call_frontend(function_name: str, *args: Any):
    window = get_window()
    if window is None:
        return None

    fn_name = json.dumps(function_name, ensure_ascii=False)
    payload = json.dumps(list(args), ensure_ascii=False, default=str)

    script = f"""
    (function() {{
        const fn = window[{fn_name}];
        if (typeof fn === 'function') {{
            return fn(...{payload});
        }}
        return null;
    }})()
    """

    try:
        return window.evaluate_js(script)
    except Exception:
        return None


def update_terminal(message: str):
    try:
        _logger.info(message)
    except Exception:
        pass
    return call_frontend("update_terminal", message)


def update_progress(current: int, total: int, text: str = ""):
    """向前端进度条推送实时进度（total <= 0 时隐藏进度条）。"""
    try:
        return call_frontend("update_progress", int(current), int(total), str(text or ""))
    except Exception:
        return None
