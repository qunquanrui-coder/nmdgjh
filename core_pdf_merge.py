# -*- coding: utf-8 -*-

import math
import re
import tempfile
from pathlib import Path, PureWindowsPath
from typing import Any, Dict, List, Sequence, Tuple, Union

import fitz

import bridge
from safe_output import publish_output


_SAFE_MERGE_URI_RE = re.compile(
    r"^(?:(?:https?|ftp)://[^\s\x00-\x1f\x7f]|(?:mailto|tel):[^\s\x00-\x1f\x7f])[^\x00-\x1f\x7f]*$",
    re.IGNORECASE,
)


def _natural_key(name: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def _normalize_sources(sources: Union[str, Sequence[str]], exclude_stem: str = "") -> List[Path]:
    raw_items: List[str] = []
    if isinstance(sources, str):
        # 支持单个路径、文件夹路径，或换行分隔的多路径
        for part in sources.replace("\r\n", "\n").split("\n"):
            p = part.strip()
            if p:
                raw_items.append(p)
    elif isinstance(sources, (list, tuple)):
        for item in sources:
            p = str(item or "").strip()
            if p:
                raw_items.append(p)

    excl_pat = (
        re.compile(rf"^{re.escape(exclude_stem)}(?: \(\d+\))?\.pdf$", re.IGNORECASE)
        if exclude_stem
        else None
    )

    pdfs: List[Path] = []
    seen = set()
    for raw in raw_items:
        p = Path(raw).resolve()
        if not p.exists():
            raise FileNotFoundError(f"路径不存在: {p}")
        if p.is_file():
            if p.suffix.lower() != ".pdf":
                raise ValueError(f"仅支持合并 PDF 文件: {p.name}")
            key = str(p).lower()
            if key not in seen:
                seen.add(key)
                pdfs.append(p)
        elif p.is_dir():
            folder_pdfs = sorted(
                (
                    f for f in p.iterdir()
                    if f.is_file()
                    and f.suffix.lower() == ".pdf"
                    and not f.name.startswith("~$")
                    and not (excl_pat and excl_pat.fullmatch(f.name))
                ),
                key=lambda x: _natural_key(x.name),
            )
            for f in folder_pdfs:
                key = str(f.resolve()).lower()
                if key not in seen:
                    seen.add(key)
                    pdfs.append(f.resolve())
    return pdfs


def _validate_output_name(name: str) -> str:
    cleaned = str(name or "").strip()
    if not cleaned:
        cleaned = "合并文档.pdf"
    if (
        cleaned.endswith(".")
        or re.search(r'[\x00-\x1f<>:"/\\|?*]', cleaned)
        or PureWindowsPath(cleaned).is_reserved()
    ):
        raise ValueError("输出文件名包含非法字符或为系统保留名")
    if Path(cleaned).suffix.lower() != ".pdf":
        cleaned += ".pdf"
    return cleaned


@bridge.expose
def run_pdf_merge(
    sources: Union[str, Sequence[str]],
    output_name: str = "合并文档.pdf",
    add_bookmarks: bool = True,
    rotate_deg: Any = 0,
    pad_even_pages: bool = False,
) -> Dict[str, Any]:
    """合并多个 PDF 或文件夹内全部 PDF，自动生成/保留书签，支持统一旋转、双面装订偶数页补白与安全防覆盖输出。"""
    try:
        if isinstance(rotate_deg, bool):
            return {"status": "error", "msg": "旋转角度必须为 0、90、180 或 270"}
        try:
            raw_rot = 0 if rotate_deg is None or (isinstance(rotate_deg, str) and not rotate_deg.strip()) else float(rotate_deg)
            if not math.isfinite(raw_rot) or not raw_rot.is_integer():
                return {"status": "error", "msg": "旋转角度必须为 0、90、180 或 270"}
            rot = int(raw_rot) % 360
        except (TypeError, ValueError, OverflowError):
            return {"status": "error", "msg": "旋转角度必须为 0、90、180 或 270"}
        if rot not in (0, 90, 180, 270):
            return {"status": "error", "msg": "旋转角度仅支持 0、90、180 或 270 度"}

        safe_name = _validate_output_name(output_name)
        pdfs = _normalize_sources(sources, exclude_stem=Path(safe_name).stem)

        if len(pdfs) < 1:
            return {"status": "error", "msg": "未找到可合并的 PDF 文件"}
        if len(pdfs) == 1 and rot == 0:
            return {"status": "error", "msg": "至少需要 2 个 PDF 文件才能执行合并（单文件仅在设置旋转角度时可整理）"}

        out_parent = pdfs[0].parent
        desired_out = out_parent / safe_name

        bridge.update_terminal(f"[*] 启动 PDF 合并引擎，共 {len(pdfs)} 个文件...")

        merged_toc: List[List[Any]] = []
        total_pages = 0
        merged_file_count = 0

        with fitz.open() as merged_doc:
            for idx, pdf_path in enumerate(pdfs, 1):
                if bridge.is_cancelled():
                    return {"status": "cancelled", "msg": f"合并任务已中止（已处理 {idx - 1}/{len(pdfs)} 个）"}

                bridge.update_progress(idx - 1, len(pdfs), f"合并 ({idx}/{len(pdfs)}): {pdf_path.name}")
                bridge.update_terminal(f"  ├─ [{idx}/{len(pdfs)}] 载入: {pdf_path.name}")

                with fitz.open(str(pdf_path)) as src_doc:
                    if getattr(src_doc, "needs_pass", False):
                        raise ValueError(f"文件「{pdf_path.name}」受密码保护，请先使用「PDF 权限解密」处理")
                    page_cnt = len(src_doc)
                    if page_cnt == 0:
                        bridge.update_terminal(f"  │  ⚠️ 跳过空文档: {pdf_path.name}")
                        continue

                    if pad_even_pages and total_pages > 0 and total_pages % 2 == 1:
                        last_rect = merged_doc[-1].rect
                        merged_doc.new_page(width=last_rect.width, height=last_rect.height)
                        total_pages += 1
                        bridge.update_terminal(
                            f"  │  📄 双面装订补白：已在「{pdf_path.name}」之前补 1 页空白页，确保新章从正面奇数页起印"
                        )

                    start_page_1based = total_pages + 1
                    merged_doc.insert_pdf(src_doc)
                    merged_file_count += 1

                    if rot != 0:
                        for p_i in range(total_pages, total_pages + page_cnt):
                            page = merged_doc[p_i]
                            page.set_rotation((int(page.rotation or 0) + rot) % 360)

                    if add_bookmarks:
                        merged_toc.append([1, pdf_path.stem, start_page_1based, {"kind": fitz.LINK_GOTO, "page": total_pages}])
                        # 记录 (源层级, 输出层级) 祖先栈，避免源 TOC 跳级时同级兄弟被错误压成子级阶梯
                        orig_stack: List[Tuple[int, int]] = [(0, 1)]
                        parent_stack: List[Tuple[int, bool]] = [(1, False)]
                        try:
                            src_toc = src_doc.get_toc(simple=False) or []
                            for item in src_toc:
                                if not isinstance(item, (list, tuple)) or len(item) < 3:
                                    continue
                                raw_l = item[0]
                                raw_p = item[2]
                                try:
                                    lvl_i = 1 if isinstance(raw_l, bool) else max(1, int(raw_l or 1))
                                    pno = -1 if isinstance(raw_p, bool) else int(raw_p)
                                except (TypeError, ValueError):
                                    continue
                                title = str(item[1] or "")
                                dest = item[3] if len(item) >= 4 and isinstance(item[3], dict) else {}

                                while len(orig_stack) > 1 and orig_stack[-1][0] >= lvl_i:
                                    orig_stack.pop()
                                clamped_lvl = min(9, orig_stack[-1][1] + 1)
                                orig_stack.append((lvl_i, clamped_lvl))
                                while parent_stack and parent_stack[-1][0] >= clamped_lvl:
                                    parent_stack.pop()

                                default_kind = fitz.LINK_GOTO if 1 <= pno <= page_cnt else fitz.LINK_NONE
                                kind = dest.get("kind", default_kind)
                                new_dest: Dict[str, Any] = {}
                                if kind in (fitz.LINK_GOTO, fitz.LINK_NAMED) and 1 <= pno <= page_cnt:
                                    new_p = total_pages + pno
                                    new_dest["kind"] = fitz.LINK_GOTO
                                    new_dest["page"] = new_p - 1
                                    if rot == 0 and kind == fitz.LINK_GOTO:
                                        pt = dest.get("to")
                                        if pt is not None and hasattr(pt, "x") and hasattr(pt, "y"):
                                            try:
                                                px, py = float(pt.x), float(pt.y)
                                                if math.isfinite(px) and math.isfinite(py):
                                                    new_dest["to"] = fitz.Point(px, py)
                                            except (TypeError, ValueError):
                                                pass
                                    z = dest.get("zoom")
                                    if isinstance(z, (int, float)) and not isinstance(z, bool) and math.isfinite(float(z)) and float(z) >= 0.0:
                                        new_dest["zoom"] = float(z)
                                    out_p = new_p
                                elif kind == fitz.LINK_URI and isinstance(dest.get("uri"), str) and _SAFE_MERGE_URI_RE.match(dest["uri"].strip()):
                                    new_dest["kind"] = fitz.LINK_URI
                                    new_dest["uri"] = dest["uri"].strip()
                                    out_p = -1
                                else:
                                    new_dest["kind"] = fitz.LINK_NONE
                                    out_p = -1

                                if parent_stack and parent_stack[-1][1]:
                                    new_dest["collapse"] = True
                                for sk in ("bold", "italic", "color"):
                                    if sk in dest and dest[sk] is not None:
                                        new_dest[sk] = dest[sk]

                                parent_stack.append((clamped_lvl, dest.get("collapse") is True))
                                merged_toc.append([clamped_lvl, title, out_p, new_dest])
                        except Exception:
                            pass

                    total_pages += page_cnt

            if total_pages == 0:
                return {"status": "error", "msg": "所有输入 PDF 均为空文档，未能生成合并结果"}

            if add_bookmarks and merged_toc:
                try:
                    merged_doc.set_toc(merged_toc, collapse=0)
                except Exception:
                    try:
                        simple_toc = []
                        s_prev = 0
                        for row in merged_toc:
                            p_val = row[2]
                            if isinstance(p_val, int) and 1 <= p_val <= total_pages:
                                s_lvl = 1 if s_prev == 0 else max(1, min(s_prev + 1, int(row[0])))
                                s_prev = s_lvl
                                simple_toc.append([s_lvl, str(row[1]), p_val])
                        if simple_toc:
                            merged_doc.set_toc(simple_toc, collapse=0)
                    except Exception:
                        pass

            if bridge.is_cancelled():
                return {"status": "cancelled", "msg": "合并任务已由用户中止"}

            bridge.update_progress(len(pdfs), len(pdfs), "正在写入合并后的 PDF...")
            with tempfile.TemporaryDirectory(prefix=".pdfmerge_", dir=str(out_parent), ignore_cleanup_errors=True) as tmp_dir:
                tmp_out = Path(tmp_dir) / safe_name
                try:
                    merged_doc.save(str(tmp_out), garbage=3, deflate=True)
                except Exception:
                    merged_doc.save(str(tmp_out))
                final_out = publish_output(tmp_out, desired_out)

        bridge.update_terminal(f"[√] PDF 合并完成: {final_out.name}（共 {merged_file_count} 个文件，{total_pages} 页）")
        return {
            "status": "success",
            "msg": f"合并完成：{final_out.name}（{merged_file_count} 份共 {total_pages} 页）",
            "data": {"output_path": str(final_out), "total_pages": total_pages, "file_count": merged_file_count},
        }
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}
