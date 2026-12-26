# -*- coding: utf-8 -*-
"""
Office COM 调度辅助模块：
优先调用 Microsoft Office（Word.Application / Excel.Application），
仅在系统未注册 MS Office COM 类或残留损坏注册表项时
自动回退至 WPS Office（KWPS.Application / wps.Application / KET.Application / et.Application），
并保持调用方模块自身的 DispatchEx 引用以兼容单元测试 Mock。
"""

from typing import Any, Callable, Sequence, Tuple

WORD_PROG_IDS: Tuple[str, ...] = ("Word.Application", "KWPS.Application", "wps.Application")
EXCEL_PROG_IDS: Tuple[str, ...] = ("Excel.Application", "KET.Application", "et.Application")

# Windows COM 类未注册 / 卸载残留 / 服务启动失败（32 位无符号 HRESULT）
# 明确排除 E_ACCESSDENIED (0x80070005) 与 CO_E_NOTINITIALIZED (0x800401F0)
_FALLBACK_HRESULTS_U32 = {
    0x800401F3,  # CO_E_CLASSSTRING
    0x80040154,  # REGDB_E_CLASSNOTREG
    0x80040151,  # REGDB_E_KEYMISSING
    0x8002801D,  # TYPE_E_LIBNOTREGISTERED
    0x80070002,  # ERROR_FILE_NOT_FOUND
    0x80080005,  # CO_E_SERVER_EXEC_FAILURE
}


def _collect_candidate_hresults(exc: Exception) -> Sequence[int]:
    hrs = []
    hresult = getattr(exc, "hresult", None)
    if isinstance(hresult, int) and not isinstance(hresult, bool):
        hrs.append(hresult & 0xFFFFFFFF)
    args = getattr(exc, "args", ())
    if args:
        if isinstance(args[0], int) and not isinstance(args[0], bool):
            hrs.append(args[0] & 0xFFFFFFFF)
        # pywintypes.com_error: (hresult, strerror, excepinfo, argerror)
        if len(args) >= 3 and isinstance(args[2], (tuple, list)) and len(args[2]) >= 6:
            scode = args[2][5]
            if isinstance(scode, int) and not isinstance(scode, bool):
                hrs.append(scode & 0xFFFFFFFF)
    return hrs


def _is_class_not_registered(exc: Exception) -> bool:
    for hr_u32 in _collect_candidate_hresults(exc):
        if hr_u32 in _FALLBACK_HRESULTS_U32:
            return True
    msg = str(exc).lower()
    return (
        "无效的类字符串" in msg
        or "没有注册类" in msg
        or "invalid class string" in msg
        or "class not registered" in msg
        or "server execution failed" in msg
    )


def dispatch_office_app(
    dispatch_fn: Callable[[str], Any],
    prog_ids: Sequence[str],
    app_label: str = "Office",
) -> Tuple[Any, str]:
    """
    依次尝试创建 COM 实例，返回 (app_instance, matched_prog_id)。
    对首个 ProgID 仅在发生「类未注册 / 卸载残留 / 服务不可用」错误时回退到后续 WPS ProgID；
    若遇权限拒绝、未初始化等其他异常则立即抛出，避免掩盖真实故障。
    """
    last_exc: Exception = RuntimeError(f"未检测到可用的 {app_label} COM 组件")
    for idx, prog_id in enumerate(prog_ids):
        try:
            return dispatch_fn(prog_id), prog_id
        except Exception as exc:
            last_exc = exc
            if idx < len(prog_ids) - 1 and _is_class_not_registered(exc):
                continue
            raise
    raise last_exc


def dispatch_word_app(dispatch_fn: Callable[[str], Any]) -> Tuple[Any, str]:
    return dispatch_office_app(dispatch_fn, WORD_PROG_IDS, app_label="Word / WPS 文字")


def dispatch_excel_app(dispatch_fn: Callable[[str], Any]) -> Tuple[Any, str]:
    return dispatch_office_app(dispatch_fn, EXCEL_PROG_IDS, app_label="Excel / WPS 表格")


def open_word_document(
    word: Any,
    path_str: str,
    *,
    read_only: bool = True,
    prog_id: str = "Word.Application",
    password: str = "__QUANMO_NO_PWD__",
) -> Any:
    """
    兼容 Microsoft Word 与 WPS Office 的安全 Documents.Open 包装：
    - Microsoft Word 传入完整防弹窗参数（含 NoEncodingDialog / OpenAndRepair / Visible=False）；
    - WPS 或遇 DISP_E_UNKNOWNNAME 时自动降级为基础安全参数，避免部分 WPS 版本报未知命名参数错误。
    """
    base_kwargs = {
        "ConfirmConversions": False,
        "ReadOnly": read_only,
        "AddToRecentFiles": False,
        "PasswordDocument": password,
        "WritePasswordDocument": password,
    }
    if prog_id == "Word.Application":
        try:
            return word.Documents.Open(
                path_str,
                Visible=False,
                OpenAndRepair=False,
                NoEncodingDialog=True,
                **base_kwargs,
            )
        except Exception as exc:
            # 仅在参数不兼容（DISP_E_UNKNOWNNAME = 0x80020006）时降级重试
            if 0x80020006 not in _collect_candidate_hresults(exc):
                raise
    return word.Documents.Open(path_str, **base_kwargs)
