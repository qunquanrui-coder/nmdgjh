# -*- coding: utf-8 -*-
"""
Word 文档大纲拆分引擎 (终极防卡死极速版)
彻底移除了 O(N) 级别的段落遍历，全系采用 C++ 层面的原生 Find 搜索。
"""
import bridge
import com_office
import re
import time
import ctypes
import threading
import gc
import pythoncom
import win32com.client as win32
from pathlib import Path, PureWindowsPath
from typing import Dict, Any, List, Optional
from safe_output import new_output_directory

try:
    from docx import Document as DocxDocument
    from docx.oxml.ns import qn
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False


class WordSplitterEngine:
    def __init__(self) -> None:
        self._stop_event = threading.Event()

    def _apply_speed_hacks(self, word: Any, prog_id: str = "Word.Application") -> Dict[str, Any]:
        # 对 Microsoft Word 保持 fail-closed 禁用宏；WPS 回退实例若未暴露 AutomationSecurity 则安全降级
        if prog_id == "Word.Application":
            word.AutomationSecurity = 3
        else:
            try:
                word.AutomationSecurity = 3
            except Exception:
                pass
        saved: Dict[str, Any] = {}
        try:
            word.ScreenUpdating = False
            for attr in ("Pagination", "CheckSpellingAsYouType", "CheckGrammarAsYouType"):
                try:
                    saved[attr] = getattr(word.Options, attr)
                    setattr(word.Options, attr, False)
                except Exception:
                    pass
            word.DisplayAlerts = 0
        except pythoncom.com_error:
            pass
        return saved

    def _restore_word_options(self, word: Any, saved: Dict[str, Any]) -> None:
        if not word or not saved:
            return
        for attr, val in saved.items():
            try:
                setattr(word.Options, attr, val)
            except Exception:
                pass

    def _clear_clipboard(self) -> None:
        try:
            if ctypes.windll.user32.OpenClipboard(None):
                try:
                    ctypes.windll.user32.EmptyClipboard()
                finally:
                    ctypes.windll.user32.CloseClipboard()
        except OSError:
            pass

    def scan_outline(self, doc_path: Path) -> Dict[int, int]:
        level_counts: Dict[int, int] = {}
        
        # 1. 优先使用 python-docx 极速扫描 (强化了对中文样式的泛化识别)
        if DOCX_AVAILABLE and doc_path.suffix.lower() == '.docx':
            try:
                doc = DocxDocument(str(doc_path))
                for para in doc.paragraphs:
                    lvl: Optional[int] = None
                    
                    # 尝试强制从样式名提取 (兼容不规范的标书排版)
                    if para.style and para.style.name:
                        s_name = para.style.name.replace(" ", "")
                        m = re.fullmatch(r'(?:Heading|标题)(\d+)', s_name, re.IGNORECASE)
                        if m:
                            lvl = int(m.group(1))
                    
                    # 尝试从段落 XML 及样式继承链提取 w:outlineLvl（兼容中文模板自定义样式）
                    if not lvl:
                        pPr = getattr(para._element, 'pPr', None)
                        if pPr is not None:
                            outline = pPr.find(qn('w:outlineLvl'))
                            if outline is not None:
                                try: lvl = int(outline.val) + 1
                                except ValueError: pass
                    if not lvl and para.style is not None:
                        seen_styles = set()
                        cur_style = para.style
                        while cur_style is not None and id(cur_style) not in seen_styles:
                            seen_styles.add(id(cur_style))
                            st_elem = getattr(cur_style, '_element', None)
                            st_pPr = st_elem.find(qn('w:pPr')) if st_elem is not None else None
                            if st_pPr is not None:
                                outline = st_pPr.find(qn('w:outlineLvl'))
                                if outline is not None:
                                    try:
                                        val = int(outline.val) + 1
                                        if 1 <= val <= 9:
                                            lvl = val
                                            break
                                    except ValueError:
                                        pass
                            cur_style = getattr(cur_style, 'base_style', None)
                                
                    if lvl and 1 <= lvl <= 9 and para.text.strip():
                        level_counts[lvl] = level_counts.get(lvl, 0) + 1
            except Exception as e:
                print(f"[Warn] docx 极速引擎解析失败，准备降级: {e}")

        # 2. 降级方案：COM 接口 (严禁段落遍历，改用极速原生 Find 引擎)
        if not level_counts:
            pythoncom.CoInitialize()
            word: Any = None
            saved_opts: Dict[str, Any] = {}
            try:
                word, matched_prog = com_office.dispatch_word_app(win32.DispatchEx)
                word.Visible = False
                saved_opts = self._apply_speed_hacks(word, prog_id=matched_prog)
                doc = word.Documents.Open(
                    str(doc_path.resolve()),
                    ConfirmConversions=False,
                    ReadOnly=True,
                    AddToRecentFiles=False,
                    PasswordDocument="",
                    WritePasswordDocument="",
                )

                for lvl in range(1, 10):
                    rng = doc.Range(0, 0)
                    rng.Find.ClearFormatting()
                    rng.Find.ParagraphFormat.OutlineLevel = lvl
                    rng.Find.Text = ""
                    rng.Find.Forward = True
                    rng.Find.Wrap = 0 # wdFindStop
                    
                    iters = 0
                    # 设置绝对熔断器，防止特殊字符导致死循环
                    while rng.Find.Execute() and iters < 3000:
                        iters += 1
                        try:
                            clean_text = re.sub(r'[\x00-\x1f\s]', '', rng.Text)
                            if clean_text:
                                level_counts[lvl] = level_counts.get(lvl, 0) + 1
                        except pythoncom.com_error:
                            pass
                        # 强行推进搜索指针，避开原地打转
                        rng.Collapse(0) # wdCollapseEnd

                doc.Close(0)
            except Exception as e:
                print(f"[ERROR] COM 扫描失败: {e}")
            finally:
                gc.collect()
                if word:
                    self._restore_word_options(word, saved_opts)
                    try: word.Quit(0)
                    except Exception: pass
                pythoncom.CoUninitialize()
                
        return level_counts

    def split_document(self, doc_path: Path, out_dir: Path, target_level: int, res_container: Dict[str, Any]) -> None:
        pythoncom.CoInitialize()
        word: Any = None
        source_doc: Any = None
        saved_opts: Dict[str, Any] = {}
        try:
            res_container['msg'] = "[*] 拉起底层 Word / WPS 进程并加载文件..."
            word, matched_prog = com_office.dispatch_word_app(win32.DispatchEx)
            word.Visible = False
            saved_opts = self._apply_speed_hacks(word, prog_id=matched_prog)

            source_doc = word.Documents.Open(
                str(doc_path.resolve()),
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
                PasswordDocument="",
                WritePasswordDocument="",
            )
            doc_end_pos = source_doc.Range().End

            all_headings_dict: Dict[int, Dict[str, Any]] = {}
            res_container['msg'] = "[*] 启动极速雷达精确定位大纲节点..."

            # 仅搜索目标级别及以上的标题，直接截断底层遍历
            for lvl in range(1, target_level + 1):
                rng = source_doc.Range(0, 0)
                rng.Find.ClearFormatting()
                rng.Find.ParagraphFormat.OutlineLevel = lvl
                rng.Find.Text = ""
                rng.Find.Forward = True
                rng.Find.Wrap = 0 
                
                iters = 0
                while rng.Find.Execute() and iters < 5000:
                    iters += 1
                    try:
                        clean_text = re.sub(r'[\x00-\x1f\s]', '', rng.Text)
                        if clean_text and rng.Start not in all_headings_dict:
                            # 避开可能导致异常的表格区域
                            try: in_tbl = rng.Information(12)
                            except Exception: in_tbl = False
                            
                            if not in_tbl:
                                para = rng.Paragraphs(1)
                                all_headings_dict[rng.Start] = {'start': rng.Start, 'level': lvl, 'para': para}
                    except Exception: pass
                    rng.Collapse(0)

            all_headings = [all_headings_dict[k] for k in sorted(all_headings_dict.keys())]

            target_nodes: List[Dict[str, Any]] = []
            for idx, h in enumerate(all_headings):
                if h['level'] == target_level:
                    end_pos = doc_end_pos
                    for next_h in all_headings[idx + 1:]:
                        if next_h['level'] <= target_level:
                            end_pos = next_h['start']
                            break
                    target_nodes.append({'start': h['start'], 'end': end_pos, 'para': h['para']})

            total = len(target_nodes)
            if total == 0:
                res_container['status'] = 'error'
                res_container['error'] = f"未在文档中找到级别为 {target_level} 的有效大纲标题。"
                return

            out_dir.parent.mkdir(parents=True, exist_ok=True)
            out_path = new_output_directory(out_dir.resolve())
            res_container['out_dir'] = out_path.name
            res_container['out_dir_full'] = str(out_path)

            for idx, node in enumerate(target_nodes):
                if self._stop_event.is_set() or bridge.is_cancelled():
                    res_container['cancelled'] = True
                    break
                bridge.update_progress(idx, total, f"拆解 Word ({idx + 1}/{total})")
                start_pos = node['start']
                end_pos = node['end']

                safe_name = re.sub(r'[\x00-\x1f\\/:*?"<>|\r\n\t]', "_", node['para'].Range.Text.strip())[:80].rstrip(" .")
                if not safe_name or PureWindowsPath(safe_name).is_reserved():
                    safe_name = f"未命名拆分段_{idx + 1}"

                res_container['msg'] = f"  └─ 正在拆分 ({idx + 1}/{total}): {safe_name[:20]}..."

                max_retries = 10
                for attempt in range(max_retries):
                    new_doc: Any = None
                    try:
                        source_doc.Range(start_pos, end_pos).Copy()
                        time.sleep(0.5)

                        new_doc = word.Documents.Add()
                        new_doc.Range().PasteAndFormat(16)

                        # 仅当首段为空回车且不含表格/图片时清理头部空段落，避免误删标题
                        try:
                            if new_doc.Paragraphs.Count > 1:
                                first_p = new_doc.Paragraphs(1)
                                first_clean = re.sub(r'[\x00-\x1f\s]', '', first_p.Range.Text or '')
                                if (
                                    not first_clean
                                    and first_p.Range.Tables.Count == 0
                                    and first_p.Range.InlineShapes.Count == 0
                                ):
                                    first_p.Range.Delete()
                        except pythoncom.com_error:
                            pass

                        # 清理尾部顽固的排版符
                        try:
                            last_d_end = -1
                            while True:
                                d_end = new_doc.Range().End
                                if d_end <= 1 or d_end == last_d_end: break
                                last_d_end = d_end

                                last_char_rng = new_doc.Range(d_end - 2, d_end - 1)
                                char = last_char_rng.Text

                                if not char: break
                                if char == '\x0c':
                                    # 仅删除手动分页符 ^m，严禁误删分节符 ^b
                                    chk = last_char_rng.Duplicate
                                    chk.Find.ClearFormatting()
                                    chk.Find.Text = "^b"
                                    chk.Find.Forward = True
                                    chk.Find.Wrap = 0
                                    if chk.Find.Execute():
                                        break
                                    last_char_rng.Delete()
                                elif char in ('\x0e', '\x0b', '\n', ' ', '\t', '\u3000', '\xa0'):
                                    last_char_rng.Delete()
                                elif char == '\r':
                                    p_count = new_doc.Paragraphs.Count
                                    if p_count <= 1: break
                                    prev_p = new_doc.Paragraphs(p_count - 1)
                                    if prev_p.Range.Tables.Count > 0: break
                                    last_char_rng.Delete()
                                else: break
                        except pythoncom.com_error:
                            pass

                        final_file = out_path / f"{safe_name}.docx"
                        dup_idx = 1
                        while final_file.exists():
                            final_file = out_path / f"{safe_name} ({dup_idx}).docx"
                            dup_idx += 1

                        new_doc.SaveAs2(str(final_file), 16)
                        new_doc.Close(0)
                        break

                    except Exception as e:
                        if new_doc:
                            try: new_doc.Close(0)
                            except pythoncom.com_error: pass

                        err_str = str(e)
                        if "2147418111" in err_str or "拒绝" in err_str or "rejected" in err_str:
                            if attempt == max_retries - 1:
                                raise RuntimeError(f"Word 底层引擎持续拒绝响应: {err_str}")
                            time.sleep(3 + attempt * 2)
                            pythoncom.PumpWaitingMessages()
                            self._clear_clipboard()
                            gc.collect()
                        else:
                            raise e
                    pythoncom.PumpWaitingMessages()

                if idx % 5 == 0:
                    self._clear_clipboard()
                    gc.collect()

            res_container['status'] = 'ok'
            res_container['total'] = total

        except Exception as e:
            res_container['status'] = 'error'
            res_container['error'] = str(e)
        finally:
            all_headings_dict.clear() if 'all_headings_dict' in locals() else None
            target_nodes.clear() if 'target_nodes' in locals() else None
            all_headings.clear() if 'all_headings' in locals() else None
            gc.collect()

            if source_doc:
                try: source_doc.Close(0)
                except pythoncom.com_error: pass
            if word:
                self._restore_word_options(word, saved_opts)
                try: word.Quit(0)
                except pythoncom.com_error: pass
            source_doc = None
            word = None
            gc.collect()
            pythoncom.CoUninitialize()


_engine = WordSplitterEngine()


@bridge.expose
def handle_file_selection(path_str: str) -> Dict[str, str]:
    p = Path(path_str)
    return {"out_dir": str(p.parent / f"{p.stem}_拆分结果")}


@bridge.expose
def get_word_outline(doc_path: str) -> Dict[str, Any]:
    try:
        if not str(doc_path or "").strip():
            return {"status": "error", "status_text": "⚠️ 请先选择有效的 Word 文件", "options": []}
        counts = _engine.scan_outline(Path(doc_path))
        if not counts:
            return {
                "status": "error",
                "recommended": None,
                "status_text": "❌ 未发现有效大纲(检查格式)",
                "options": ["无可用级别"],
            }

        valid = [(l, c) for l, c in counts.items() if 1 < c <= 150]
        rec_lvl = max(valid, key=lambda x: x[1])[0] if valid else min(counts.keys())
        opts = [f"级别 {l} ({c}处)" for l, c in sorted(counts.items())]

        return {
            "recommended": rec_lvl,
            "status_text": f"✅ 建议级别 {rec_lvl}",
            "options": opts,
            "status": "success"
        }
    except Exception as e:
        return {"status": "error", "status_text": f"⚠️ 分析出错: {e}", "options": []}


@bridge.expose
def run_word_split(doc_path: str, out_dir: str, target_level_str: str, recommended_lvl: int) -> Dict[str, Any]:
    if not str(doc_path or "").strip() or not str(out_dir or "").strip():
        return {"status": "error", "msg": "请重新选择要拆分的 Word 文件"}
    if "推荐" in str(target_level_str or "") or not any(char.isdigit() for char in str(target_level_str or "")):
        target = int(recommended_lvl) if recommended_lvl else 1
    else:
        match = re.search(r'\d+', str(target_level_str))
        target = int(match.group()) if match else 1
    if not (1 <= target <= 9):
        return {"status": "error", "msg": "拆分大纲级别必须在 1 ~ 9 之间"}

    try:
        res_container: Dict[str, Any] = {'status': 'pending', 'msg': '', 'error': ''}
        final_out_dir = str(Path(out_dir) / f"按级别{target}拆分")

        t = threading.Thread(target=_engine.split_document, args=(Path(doc_path), Path(final_out_dir), target, res_container))
        t.start()

        last_msg = ""
        while t.is_alive():
            time.sleep(0.5)
            curr_msg = res_container.get('msg', '')
            if curr_msg and curr_msg != last_msg:
                bridge.update_terminal(curr_msg)
                last_msg = curr_msg

        if res_container.get('status') == 'error':
            raise RuntimeError(res_container.get('error'))
        if res_container.get('cancelled'):
            return {
                "status": "cancelled",
                "msg": "Word 拆解任务已由用户中止",
                "data": {"output_path": res_container.get('out_dir_full', final_out_dir)},
            }

        saved_dir = res_container.get('out_dir', f"按级别{target}拆分")
        saved_dir_full = res_container.get('out_dir_full', final_out_dir)
        total_cnt = res_container.get('total', 0)
        return {
            "status": "success",
            "msg": f"共拆解 {total_cnt} 个文档，保存至: {saved_dir}",
            "data": {"output_path": saved_dir_full},
        }
    except Exception as e:
        return {"status": "error", "msg": str(e)}
