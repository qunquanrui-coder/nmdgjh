# -*- coding: utf-8 -*-

import bridge
import com_office
import time
import threading
import gc
import uuid
import traceback
from pathlib import Path
from typing import Any, Dict, List, Optional

import pythoncom
import win32com.client
import pywintypes
from safe_output import publish_output


class ComManager:
    @classmethod
    def init(cls) -> None:
        pythoncom.CoInitialize()

    @classmethod
    def uninit(cls) -> None:
        pythoncom.CoUninitialize()


def _start_heartbeat(label: str, state: Dict[str, Any], interval: int = 5):
    stop_event = threading.Event()
    start_time = time.time()

    def worker() -> None:
        while not stop_event.wait(interval):
            stage = state.get("stage", "处理中")
            current = state.get("current")
            total = state.get("total")
            elapsed = int(time.time() - start_time)
            if current is not None and total:
                bridge.update_terminal(f"⏳ [{label}] {stage}: {current}/{total}，已耗时 {elapsed}s")
            else:
                bridge.update_terminal(f"⏳ [{label}] {stage}，已耗时 {elapsed}s")

    thread = threading.Thread(target=worker, daemon=True)
    thread.start()
    return stop_event, thread


def _stop_heartbeat(stop_event, thread) -> None:
    stop_event.set()
    try:
        thread.join(timeout=1)
    except Exception:
        pass


_ALL_OFFICE_EXTS = {".doc", ".docx", ".xls", ".xlsx"}


def _collect_input_files(root: Path, recursive: bool, exts: set[str]) -> List[Path]:
    if root.is_file():
        # 单文件模式允许用户显式选定/拖入任意受支持的 Office 格式，不受文件夹过滤复选框限制
        if root.suffix.lower() in _ALL_OFFICE_EXTS and not root.name.startswith("~$"):
            return [root]
        return []

    if not root.is_dir():
        return []

    iterator = root.rglob("*") if recursive else root.iterdir()
    files = [
        p for p in iterator
        if p.is_file() and p.suffix.lower() in exts and not p.name.startswith("~$")
    ]
    files.sort(key=lambda x: str(x).lower())
    return files


def _safe_close_doc(doc: Any) -> None:
    if doc is not None:
        try:
            doc.Close(0)
        except Exception:
            pass


def _safe_close_wb(wb: Any) -> None:
    if wb is not None:
        try:
            wb.Close(False)
        except Exception:
            pass


def _safe_quit_word(word: Any) -> None:
    if word is not None:
        try:
            word.Quit(0)
        except Exception:
            pass


def _safe_quit_excel(excel: Any) -> None:
    if excel is not None:
        try:
            excel.Quit()
        except Exception:
            pass


def _safe_unlink(path: Path) -> None:
    try:
        if path.exists():
            path.unlink()
    except Exception:
        pass


def _export_word_document(
    doc: Any,
    tmp_out: Path,
    bookmark_mode: str,
    pdf_a: bool,
    progress_callback=None,
    include_markup: bool = False,
) -> None:
    # 标书防错版预警：检查是否存在未接受修订或残留批注
    try:
        rev_cnt = int(getattr(getattr(doc, "Revisions", None), "Count", 0) or 0)
        cm_cnt = int(getattr(getattr(doc, "Comments", None), "Count", 0) or 0)
        if rev_cnt > 0 or cm_cnt > 0:
            if include_markup:
                bridge.update_terminal(f"  ├─ ℹ️ 检测到修订 {rev_cnt} 处、批注 {cm_cnt} 条，将按「内审带批注模式」导出")
            else:
                bridge.update_terminal(
                    f"  ├─ ⚠️ 风险提示：文档含未接受修订 {rev_cnt} 处、批注 {cm_cnt} 条（已按纯净正文隐藏导出；定稿前建议先运行「标书防废标脱敏」）"
                )
    except Exception:
        pass

    if progress_callback:
        progress_callback("更新目录与图表目录")
    try:
        if doc.TablesOfContents.Count > 0:
            for toc in doc.TablesOfContents:
                toc.Update()
    except Exception:
        pass
    try:
        if doc.TablesOfFigures.Count > 0:
            for tof in doc.TablesOfFigures:
                tof.Update()
    except Exception:
        pass

    if progress_callback:
        progress_callback("重新分页")
    try:
        doc.Repaginate()
    except Exception:
        pass

    if progress_callback:
        progress_callback("导出 PDF")
    doc.ExportAsFixedFormat(
        str(tmp_out),
        17,  # wdFormatPDF
        Item=7 if include_markup else 0,  # 7=wdExportDocumentWithMarkup, 0=wdExportDocumentContent
        CreateBookmarks={"标题": 1, "Word书签": 2}.get(bookmark_mode, 0),
        DocStructureTags=True,
        UseISO19005_1=pdf_a,
    )


@bridge.expose
def run_word2pdf(
    input_path: str,
    recursive: bool,
    include_doc: bool,
    include_xls: bool,
    bookmark_mode: str,
    pdf_a: bool,
    include_markup: bool = False,
    excel_fit_width: bool = False,
) -> Dict[str, Any]:
    """
    批量将 Word/Excel 文件转换为 PDF。
    包含针对 Word 导出末尾空白页的专项修复。
    """

    if not (input_path or "").strip():
        return {"status": "error", "msg": "请选择要转换的 Office 文件或文件夹", "data": None}
    ComManager.init()

    word: Optional[Any] = None
    excel: Optional[Any] = None
    doc: Optional[Any] = None
    wb: Optional[Any] = None
    saved_word_opts: Dict[str, Any] = {}

    def _ensure_word():
        nonlocal word, saved_word_opts
        if word is None:
            word, _ = com_office.dispatch_word_app(win32com.client.DispatchEx)
            word.Visible = 0
            word.DisplayAlerts = 0
            try:
                word.AutomationSecurity = 3
            except Exception:
                pass
            saved_word_opts = {}
            for attr, target_val in (("UsePrinterMetrics", True), ("Pagination", True)):
                try:
                    saved_word_opts[attr] = getattr(word.Options, attr)
                    setattr(word.Options, attr, target_val)
                except Exception:
                    pass
        return word

    def _ensure_excel():
        nonlocal excel
        if excel is None:
            excel, _ = com_office.dispatch_excel_app(win32com.client.DispatchEx)
            excel.Visible = 0
            excel.DisplayAlerts = 0
            try:
                excel.AutomationSecurity = 3
            except Exception:
                pass
        return excel

    try:
        root = Path(input_path.strip()).resolve()
        if not root.exists():
            raise FileNotFoundError(f"输入路径不存在: {root}")

        exts = {".docx"}
        if include_doc:
            exts.add(".doc")
        if include_xls:
            exts.update({".xlsx", ".xls"})

        files = _collect_input_files(root, recursive, exts)
        if not files:
            return {
                "status": "error",
                "msg": "未找到可转换的 Word / Excel 文件",
                "data": None,
            }

        success_count = 0
        failed_items: List[str] = []
        last_output_path: Optional[Path] = None

        for i, src in enumerate(files, 1):
            if bridge.is_cancelled():
                return {
                    "status": "cancelled",
                    "msg": f"任务已中止（已完成 {success_count}/{len(files)} 个）",
                    "data": {"output_path": str(root if root.is_dir() else root.parent)},
                }
            tmp_out: Optional[Path] = None
            keep_tmp = False
            heartbeat_state = {"stage": "准备转换", "current": i, "total": len(files)}
            stop_event, heartbeat_thread = _start_heartbeat(src.name, heartbeat_state)

            bridge.update_progress(i - 1, len(files), f"导出 {src.name} ({i}/{len(files)})")
            bridge.update_terminal(f"[*] 转换中 ({i}/{len(files)}): {src.name}")

            out = src.with_suffix(".pdf")
            tmp_out = out.with_name(f"{out.stem}__tmp__{uuid.uuid4().hex[:6]}.pdf")

            try:
                if src.suffix.lower() in (".doc", ".docx"):
                    word_app = _ensure_word()
                    heartbeat_state["stage"] = "打开 Word 文档"
                    doc = word_app.Documents.Open(
                        str(src.resolve()),
                        ConfirmConversions=False,
                        ReadOnly=True,
                        AddToRecentFiles=False,
                        PasswordDocument="",
                    )
                    _export_word_document(
                        doc,
                        tmp_out,
                        bookmark_mode,
                        pdf_a,
                        lambda stage: heartbeat_state.update({"stage": stage}),
                        include_markup=bool(include_markup),
                    )
                    _safe_close_doc(doc)
                    doc = None

                else:
                    excel_app = _ensure_excel()
                    heartbeat_state["stage"] = "打开 Excel 工作簿"
                    wb = excel_app.Workbooks.Open(
                        str(src.resolve()),
                        UpdateLinks=0,
                        ReadOnly=True,
                        Password="",
                    )
                    if excel_fit_width:
                        heartbeat_state["stage"] = "设置宽表自适应 1 页宽"
                        try:
                            for ws in wb.Worksheets:
                                try:
                                    # xlSheetHidden == 0, xlSheetVeryHidden == 2；仅跳过隐藏工作表，保留可见工作表（-1 或 True）
                                    if getattr(ws, "Visible", -1) in (0, 2, False):
                                        continue
                                    ws.PageSetup.Zoom = False
                                    ws.PageSetup.FitToPagesWide = 1
                                    ws.PageSetup.FitToPagesTall = False
                                except Exception:
                                    pass
                        except Exception:
                            pass
                    heartbeat_state["stage"] = "导出 Excel PDF"
                    wb.ExportAsFixedFormat(
                        0,  # xlTypePDF
                        str(tmp_out),
                        Quality=0,
                        IgnorePrintAreas=False,
                    )
                    _safe_close_wb(wb)
                    wb = None

                heartbeat_state["stage"] = "保存输出文件"
                try:
                    actual_out = publish_output(tmp_out, out)
                    bridge.update_terminal(f"[√] 完成: {actual_out.name}")
                    last_output_path = actual_out
                    success_count += 1
                except OSError as exc:
                    keep_tmp = True
                    bridge.update_terminal(f"[!] 保存失败，已保留临时结果: {tmp_out.name} ({exc})")
                    last_output_path = tmp_out
                    success_count += 1
                bridge.update_progress(i, len(files), f"已导出 {i}/{len(files)}")

            except pywintypes.com_error as e:
                bridge.update_terminal(f"❌ 失败 {src.name}: COM 交互错误 {e}")
                failed_items.append(src.name)
                # RPC 断开/服务器崩溃时重置失效代理，避免拖垮同批后续文件
                hresult = e.args[0] if getattr(e, "args", None) else None
                if hresult in (-2147023174, -2147417851, -2147023170, -2147417848, -2147023169):
                    if src.suffix.lower() in (".doc", ".docx"):
                        _safe_quit_word(word)
                        word = None
                    else:
                        _safe_quit_excel(excel)
                        excel = None

            except PermissionError as e:
                bridge.update_terminal(f"❌ 失败 {src.name}: 权限不足 {e}")
                failed_items.append(src.name)

            except Exception as e:
                bridge.update_terminal(f"❌ 失败 {src.name}: {e}")
                failed_items.append(src.name)

            finally:
                _stop_heartbeat(stop_event, heartbeat_thread)
                _safe_close_doc(doc)
                _safe_close_wb(wb)
                doc = None
                wb = None

                if tmp_out is not None and tmp_out.exists() and not keep_tmp:
                    _safe_unlink(tmp_out)

                if i % 10 == 0:
                    gc.collect()

        output_ref = str(last_output_path if (root.is_file() and last_output_path is not None) else root)
        if failed_items and success_count == 0:
            return {
                "status": "error",
                "msg": f"全部转换失败，共 {len(failed_items)} 个文件。请查看终端日志。",
                "data": {"success": success_count, "failed": failed_items},
            }

        if failed_items:
            return {
                "status": "partial",
                "msg": f"部分转换完成：成功 {success_count} 个，失败 {len(failed_items)} 个。请查看终端日志。",
                "data": {"success": success_count, "failed": failed_items, "output_path": output_ref},
            }

        return {"status": "success", "msg": f"共成功转换 {success_count} 个文件", "data": {"output_path": output_ref}}

    except Exception as e:
        import logging
        logging.getLogger("core_word2pdf").exception("Word/Excel 转 PDF 异常: %s", e)
        bridge.update_terminal(f"❌ 严重错误: {str(e)}")
        return {"status": "error", "msg": str(e), "data": None}

    finally:
        _safe_close_doc(doc)
        _safe_close_wb(wb)
        if word is not None and saved_word_opts:
            for attr, val in saved_word_opts.items():
                try:
                    setattr(word.Options, attr, val)
                except Exception:
                    pass
        _safe_quit_word(word)
        _safe_quit_excel(excel)
        doc = wb = word = excel = None
        gc.collect()
        ComManager.uninit()
