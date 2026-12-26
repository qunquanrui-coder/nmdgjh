# -*- coding: utf-8 -*-
import bridge
import difflib
import threading
import time
import tempfile
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
from safe_output import publish_output

try:
    import docx
except Exception:
    docx = None
try:
    import fitz
except Exception:
    fitz = None


def _start_heartbeat(label, state, interval=5):
    stop_event = threading.Event()
    start_time = time.time()

    def worker():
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


def _stop_heartbeat(stop_event, thread):
    stop_event.set()
    try:
        thread.join(timeout=1)
    except Exception:
        pass


def _read_docx_lines(path: Path, progress=None):
    d = docx.Document(str(path))
    lines = []
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    def read_blocks(container, element, location=""):
        table_no = 0
        for child in element.iterchildren():
            if isinstance(child, CT_P):
                value = (Paragraph(child, container).text or "").strip()
                if value:
                    lines.append((len(lines) + 1, f"{location}{value}"))
            elif isinstance(child, CT_Tbl):
                table_no += 1
                table = Table(child, container)
                seen_tcs = set()
                for row_no, row in enumerate(table.rows, 1):
                    for col_no, cell in enumerate(row.cells, 1):
                        tc = cell._tc
                        if tc in seen_tcs:
                            continue
                        seen_tcs.add(tc)
                        label = f"{location}表格{table_no}第{row_no}行第{col_no}列："
                        read_blocks(cell, cell._tc, label)
            if progress and len(lines) and len(lines) % 200 == 0:
                progress("读取 Word 段落与表格", len(lines), None)

    read_blocks(d, d.element.body)

    # 仅追加当前节生效的页眉/页脚文本（尊重 different_first_page 与 odd_and_even_pages，避免误读隐藏旧 XML）
    seen_hf = set()
    use_even = bool(getattr(d.settings, "odd_and_even_pages_header_footer", False))
    for s_idx, sec in enumerate(d.sections, 1):
        hf_pairs = [
            (f"第{s_idx}节页眉：", sec.header),
            (f"第{s_idx}节页脚：", sec.footer),
        ]
        if getattr(sec, "different_first_page_header_footer", False):
            hf_pairs.extend([
                (f"第{s_idx}节首页页眉：", sec.first_page_header),
                (f"第{s_idx}节首页页脚：", sec.first_page_footer),
            ])
        if use_even:
            hf_pairs.extend([
                (f"第{s_idx}节偶数页眉：", sec.even_page_header),
                (f"第{s_idx}节偶数页脚：", sec.even_page_footer),
            ])
        for hf_lbl, hf in hf_pairs:
            if hf is None:
                continue
            hf_el = getattr(hf, "_element", None)
            if hf_el is None or hf_el in seen_hf:
                continue
            seen_hf.add(hf_el)
            read_blocks(hf, hf_el, hf_lbl)

    return lines


def _read_pdf_lines(path: Path, progress=None):
    """提取 PDF 纯文本行（页码保存在元组首项，不拼入待比对文本，避免插入封面导致全篇页码漂移误报）。"""
    if fitz is None:
        raise RuntimeError("缺少 PyMuPDF 依赖，无法比对 PDF 文档")
    lines = []
    with fitz.open(str(path)) as doc:
        if getattr(doc, "needs_pass", False):
            raise ValueError(f"PDF「{path.name}」已加密，请先使用「PDF 权限解密」后再比对")
        total_pages = len(doc)
        for p_idx in range(total_pages):
            if bridge.is_cancelled():
                raise InterruptedError("比对任务已由用户中止")
            page = doc[p_idx]
            raw = page.get_text("text") or ""
            for ln in raw.splitlines():
                txt = ln.strip()
                if txt:
                    lines.append((p_idx + 1, txt))
            if progress and ((p_idx + 1) % 20 == 0 or p_idx + 1 == total_pages):
                progress(f"提取 PDF 文本 ({path.name})", p_idx + 1, total_pages)
    return lines


def _sanitize_excel_text(value):
    if not isinstance(value, str):
        return value
    cleaned = ILLEGAL_CHARACTERS_RE.sub("", value)
    if len(cleaned) > 32700:
        cleaned = cleaned[:32680] + "...[已截断]"
    return cleaned


def _format_range(start_idx: int, end_idx: int) -> str:
    if start_idx >= end_idx:
        return "-"
    if start_idx + 1 == end_idx:
        return str(start_idx + 1)
    return f"{start_idx + 1}-{end_idx}"


def _format_pdf_page_span(items, start_idx: int, end_idx: int) -> str:
    if start_idx >= end_idx:
        return "-"
    pages = [items[k][0] for k in range(start_idx, end_idx)]
    p_min, p_max = min(pages), max(pages)
    return f"第{p_min}页" if p_min == p_max else f"第{p_min}-{p_max}页"


def _diff_text(a_lines, b_lines, progress=None, pdf_mode: bool = False):
    a = [x[1] for x in a_lines]
    b = [x[1] for x in b_lines]
    if progress:
        progress("比对段落差异", None, None)
    sm = difflib.SequenceMatcher(a=a, b=b)
    changes = []
    opcodes = sm.get_opcodes()
    total = len(opcodes)
    for idx, (tag, i1, i2, j1, j2) in enumerate(opcodes, 1):
        if progress and (idx % 100 == 0 or idx == total):
            progress("扫描段落变更", idx, total)
        if tag == "equal":
            continue
        if pdf_mode:
            changes.append({
                "类型": tag,
                "原段落区间": _format_pdf_page_span(a_lines, i1, i2),
                "新段落区间": _format_pdf_page_span(b_lines, j1, j2),
                "原内容": "\n".join(f"[P{a_lines[k][0]}] {a[k]}" for k in range(i1, i2)),
                "修改后": "\n".join(f"[P{b_lines[k][0]}] {b[k]}" for k in range(j1, j2)),
            })
        else:
            changes.append({
                "类型": tag,
                "原段落区间": _format_range(i1, i2),
                "新段落区间": _format_range(j1, j2),
                "原内容": "\n".join(a[i1:i2]),
                "修改后": "\n".join(b[j1:j2]),
            })
    return changes


def _write_styled_report(out: Path, df: pd.DataFrame, is_word: bool):
    if df.empty:
        if is_word:
            df = pd.DataFrame([{"类型":"无差异","原段落区间":"","新段落区间":"","原内容":"","修改后":""}])
        else:
            df = pd.DataFrame([{"Sheet":"","Cell":"","Old":"","New":"无差异"}])
    else:
        df = df.copy()
        for col in df.columns:
            df[col] = df[col].map(_sanitize_excel_text)

    with pd.ExcelWriter(out, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="差异报告")

    wb = load_workbook(out)
    try:
        ws = wb["差异报告"]
        # Source document text is data, even when it starts with '='.
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    cell.data_type = "s"
        ws.freeze_panes = "A2"

        header_fill = PatternFill("solid", fgColor="1F4E79")
        header_font = Font(color="FFFFFF", bold=True)
        wrap_top = Alignment(wrap_text=True, vertical="top", horizontal="left")
        tag_fills = {
            "delete": PatternFill("solid", fgColor="FEE2E2"),
            "insert": PatternFill("solid", fgColor="DCFCE7"),
            "replace": PatternFill("solid", fgColor="FEF3C7"),
            "无差异": PatternFill("solid", fgColor="E0F2FE"),
        }

        for c in range(1, ws.max_column + 1):
            cell = ws.cell(1, c)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if is_word:
                ws.column_dimensions[get_column_letter(c)].width = 24 if c < 4 else 60
            else:
                ws.column_dimensions[get_column_letter(c)].width = 18 if c <= 2 else 60

        for r in range(2, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                cell.alignment = wrap_top
            if is_word:
                t_cell = ws.cell(r, 1)
                t_val = str(t_cell.value or "").strip()
                if t_val in tag_fills:
                    t_cell.fill = tag_fills[t_val]
        wb.save(out)
    finally:
        wb.close()


def _stringify_excel_formula(val):
    if val is None:
        return None
    if hasattr(val, "text"):
        return str(val.text)
    if type(val).__name__ == "DataTableFormula":
        return (
            f"DataTable(ref={getattr(val, 'ref', None)}, r1={getattr(val, 'r1', None)}, "
            f"r2={getattr(val, 'r2', None)}, dt2D={getattr(val, 'dt2D', None)}, dtr={getattr(val, 'dtr', None)})"
        )
    return str(val)


def _is_data_worksheet(ws) -> bool:
    return ws is not None and (isinstance(ws, Worksheet) or (hasattr(ws, "_cells") and hasattr(ws, "max_row")))


def _collect_sheet_coords(*sheets):
    """收集工作表中实际存在数据的单元格坐标，避免空格式行（如 104 万行）导致全表卡死，同时跳过 Chartsheet。"""
    coords = set()
    for ws in sheets:
        if not _is_data_worksheet(ws):
            continue
        cells_dict = getattr(ws, "_cells", None)
        if isinstance(cells_dict, dict):
            coords.update(cells_dict.keys())
        else:
            for r in range(1, (ws.max_row or 0) + 1):
                for c in range(1, (ws.max_column or 0) + 1):
                    coords.add((r, c))
    return sorted(coords)


@bridge.expose
def run_diff(a_path, b_path, strict):
    state = {"stage": "准备比对", "current": None, "total": None}
    stop_event, heartbeat_thread = _start_heartbeat("文档比对", state)
    try:
        if not str(a_path or "").strip() or not str(b_path or "").strip():
            return {"status": "error", "msg": "请选择要比对的两个文件"}

        def progress(stage, current=None, total=None):
            state["stage"] = stage
            state["current"] = current
            state["total"] = total

        a, b = Path(str(a_path).strip()).resolve(), Path(str(b_path).strip()).resolve()
        if not a.is_file() or not b.is_file():
            return {"status": "error", "msg": "所选比对文件不存在或无效"}
        if a.suffix.lower() != b.suffix.lower():
            return {"status": "error", "msg": "两个文件类型必须一致（同为 docx、xlsx 或 pdf）"}

        ext = a.suffix.lower()
        if ext == ".pdf":
            bridge.update_terminal("[*] 正在进行 PDF 逐页文本深度比对...")
            bridge.update_progress(15, 100, f"读取 {a.name}")
            progress(f"读取 {a.name}")
            a_lines = _read_pdf_lines(a, progress)
            if bridge.is_cancelled():
                return {"status": "cancelled", "msg": "比对任务已由用户中止"}
            bridge.update_progress(45, 100, f"读取 {b.name}")
            progress(f"读取 {b.name}")
            b_lines = _read_pdf_lines(b, progress)
            if bridge.is_cancelled():
                return {"status": "cancelled", "msg": "比对任务已由用户中止"}
            if not a_lines and not b_lines:
                return {"status": "error", "msg": "两份 PDF 均未提取到可比对文本（可能为纯图像扫描件，请先执行「PDF OCR 增强」后再比对）"}
            bridge.update_progress(75, 100, "比对差异并生成报告")
            changes = _diff_text(a_lines, b_lines, progress, pdf_mode=True)
            out = b.parent / f"{b.stem}_PDF对比报告.xlsx"
            progress("写入对比报告")
            with tempfile.TemporaryDirectory(prefix=".diff_", dir=str(b.parent)) as tmp_dir:
                tmp_output = Path(tmp_dir) / out.name
                _write_styled_report(tmp_output, pd.DataFrame(changes), is_word=True)
                out = publish_output(tmp_output, out)
            return {
                "status": "success",
                "msg": f"报告已生成: {out.name}（共 {len(changes)} 处差异）",
                "data": {"output_path": str(out)},
            }

        elif ext == ".docx":
            if docx is None:
                return {"status": "error", "msg": "未安装 python-docx 依赖"}
            bridge.update_terminal("[*] 正在进行 Word 段落深度比对...")
            bridge.update_progress(15, 100, f"读取 {a.name}")
            progress(f"读取 {a.name}")
            a_lines = _read_docx_lines(a, progress)
            if bridge.is_cancelled():
                return {"status": "cancelled", "msg": "比对任务已由用户中止"}
            bridge.update_progress(45, 100, f"读取 {b.name}")
            progress(f"读取 {b.name}")
            b_lines = _read_docx_lines(b, progress)
            if bridge.is_cancelled():
                return {"status": "cancelled", "msg": "比对任务已由用户中止"}
            bridge.update_progress(75, 100, "比对差异并生成报告")
            changes = _diff_text(a_lines, b_lines, progress, pdf_mode=False)
            out = b.parent / f"{b.stem}_Word对比报告.xlsx"
            progress("写入对比报告")
            with tempfile.TemporaryDirectory(prefix=".diff_", dir=str(b.parent)) as tmp_dir:
                tmp_output = Path(tmp_dir) / out.name
                _write_styled_report(tmp_output, pd.DataFrame(changes), is_word=True)
                out = publish_output(tmp_output, out)
            return {
                "status": "success",
                "msg": f"报告已生成: {out.name}（共 {len(changes)} 处差异）",
                "data": {"output_path": str(out)},
            }

        elif ext in (".xlsx", ".xls"):
            if ext == ".xls":
                return {"status": "error", "msg": "暂不支持旧版 .xls 直接比对，请先另存为 .xlsx 格式"}
            bridge.update_terminal("[*] 正在进行 Excel 逐单元格比对...")
            wa = wb = fa = fb = None
            skipped_sheets = []
            try:
                progress(f"打开 {a.name}")
                wa = load_workbook(a, data_only=True)
                progress(f"打开 {b.name}")
                wb = load_workbook(b, data_only=True)
                fa = load_workbook(a, data_only=False)
                fb = load_workbook(b, data_only=False)
                changes = []
                sheets = sorted(set(wa.sheetnames) | set(wb.sheetnames))
                for sheet_idx, s in enumerate(sheets, 1):
                    if bridge.is_cancelled():
                        return {"status": "cancelled", "msg": "比对任务已由用户中止"}
                    bridge.update_progress(sheet_idx - 1, max(1, len(sheets)), f"比对工作表 {s} ({sheet_idx}/{len(sheets)})")
                    try:
                        sa = wa[s] if s in wa.sheetnames else None
                        sb = wb[s] if s in wb.sheetnames else None
                        fsa = fa[s] if s in fa.sheetnames else None
                        fsb = fb[s] if s in fb.sheetnames else None
                        if not any(_is_data_worksheet(ws) for ws in (sa, sb, fsa, fsb)):
                            bridge.update_terminal(f"  └─ 跳过非数据工作表(如图表页): {s}")
                            continue
                        sa_cells = sa._cells if (_is_data_worksheet(sa) and isinstance(getattr(sa, "_cells", None), dict)) else {}
                        sb_cells = sb._cells if (_is_data_worksheet(sb) and isinstance(getattr(sb, "_cells", None), dict)) else {}
                        fsa_cells = fsa._cells if (_is_data_worksheet(fsa) and isinstance(getattr(fsa, "_cells", None), dict)) else {}
                        fsb_cells = fsb._cells if (_is_data_worksheet(fsb) and isinstance(getattr(fsb, "_cells", None), dict)) else {}
                        coords = _collect_sheet_coords(sa, sb, fsa, fsb)
                        progress(f"扫描工作表 {s}", sheet_idx, len(sheets))
                        total_cells = len(coords)
                        for cell_idx, (r, c) in enumerate(coords, 1):
                            if cell_idx % 5000 == 0 or cell_idx == total_cells:
                                bridge.update_terminal(f"  └─ Sheet {s}: 已比对 {cell_idx}/{total_cells} 个有效单元格")
                            va = sa_cells[(r, c)].value if (r, c) in sa_cells else None
                            vb = sb_cells[(r, c)].value if (r, c) in sb_cells else None
                            if (type(va) is bool, va) != (type(vb) is bool, vb):
                                changes.append({
                                    "Sheet": s,
                                    "Cell": f"{get_column_letter(c)}{r}",
                                    "Old": str(va) if va is not None else "",
                                    "New": str(vb) if vb is not None else "",
                                })
                            ca = fsa_cells.get((r, c))
                            cb = fsb_cells.get((r, c))
                            old_formula = _stringify_excel_formula(ca.value) if ca and ca.data_type == "f" else None
                            new_formula = _stringify_excel_formula(cb.value) if cb and cb.data_type == "f" else None
                            if old_formula != new_formula:
                                changes.append({
                                    "Sheet": s,
                                    "Cell": f"{get_column_letter(c)}{r} (公式)",
                                    "Old": old_formula or "",
                                    "New": new_formula or "",
                                })
                    except Exception as sheet_err:
                        if strict:
                            raise
                        skipped_sheets.append(f"{s}: {sheet_err}")
                        bridge.update_terminal(f"  └─ ⚠️ 非严格模式跳过异常工作表 {s}: {sheet_err}")
            finally:
                for book in (wa, wb, fa, fb):
                    if book is not None:
                        try:
                            book.close()
                        except Exception:
                            pass

            out = b.parent / f"{b.stem}_Excel对比报告.xlsx"
            progress("写入对比报告")
            with tempfile.TemporaryDirectory(prefix=".diff_", dir=str(b.parent)) as tmp_dir:
                tmp_output = Path(tmp_dir) / out.name
                _write_styled_report(tmp_output, pd.DataFrame(changes), is_word=False)
                out = publish_output(tmp_output, out)
            if skipped_sheets:
                return {
                    "status": "partial",
                    "msg": f"报告已生成: {out.name}（共 {len(changes)} 处差异，跳过 {len(skipped_sheets)} 个异常工作表）",
                    "data": {"output_path": str(out)},
                }
            return {
                "status": "success",
                "msg": f"报告已生成: {out.name}（共 {len(changes)} 处差异）",
                "data": {"output_path": str(out)},
            }
        else:
            return {"status": "error", "msg": "仅支持 docx、xlsx 或 pdf 比对"}

    except InterruptedError as ie:
        return {"status": "cancelled", "msg": str(ie)}
    except Exception as e:
        return {"status": "error", "msg": str(e)}
    finally:
        _stop_heartbeat(stop_event, heartbeat_thread)
