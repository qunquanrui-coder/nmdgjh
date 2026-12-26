# -*- coding: utf-8 -*-

import math
import os
import re
import shutil
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

import bridge
from safe_output import new_output_directory, publish_output

SUPPORTED_PIPELINE_STEPS = {
    "unlock": "PDF 权限解密",
    "wordformat": "Word 排版规整",
    "word2pdf": "Office 转 PDF",
    "rmblank": "空白页智能清理",
    "pdf2img": "PDF 转图片",
    "img2pdf": "图片合成 PDF",
    "pdfclean": "扫描件去黑边",
    "pdfmerge": "PDF 合并整理",
    "watermark": "PDF 水印 / 页码",
    "ocr": "PDF OCR 增强",
    "compress": "文档极限瘦身",
    "sanitize": "标书脱敏清理",
}

_IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff"}

_STEP_SUPPORTED_EXTS = {
    "unlock": {".pdf"},
    "wordformat": {".docx", ".doc"},
    "word2pdf": {".doc", ".docx", ".xls", ".xlsx"},
    "rmblank": {".pdf", ".doc", ".docx"},
    "pdf2img": {".pdf"},
    "img2pdf": _IMAGE_EXTS,
    "pdfclean": {".pdf"},
    "pdfmerge": {".pdf"},
    "watermark": {".pdf"},
    "ocr": {".pdf"},
    "compress": {".pdf", ".docx", ".doc"},
    "sanitize": {".docx", ".pdf"},
}


def _natural_key(name: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def _collect_pipeline_inputs(
    target_paths: Union[str, Sequence[str]],
    exclude_merge_stem: str = "",
    exclude_formatted: bool = False,
    exclude_sanitized: bool = False,
) -> Tuple[List[Path], Path]:
    raw_items: List[str] = []
    if isinstance(target_paths, str):
        for ln in target_paths.replace("\r\n", "\n").split("\n"):
            if ln.strip():
                raw_items.append(ln.strip())
    elif isinstance(target_paths, (list, tuple)):
        for it in target_paths:
            if str(it or "").strip():
                raw_items.append(str(it).strip())

    merge_excl_pat = (
        re.compile(rf"^{re.escape(exclude_merge_stem)}(?: \(\d+\))?\.pdf$", re.IGNORECASE)
        if exclude_merge_stem
        else None
    )

    files: List[Path] = []
    seen = set()
    out_parent: Optional[Path] = None
    fallback_dir: Optional[Path] = None
    allowed = {".pdf", ".doc", ".docx", ".xls", ".xlsx"} | _IMAGE_EXTS
    blankbak_pat = re.compile(r"\.blankbak(?:_\d+)?(?: \(\d+\))?$", re.IGNORECASE)
    formatted_pat = re.compile(r"_已排版(?: \(\d+\))?$", re.IGNORECASE)
    sanitized_pat = re.compile(r"_已脱敏(?: \(\d+\))?$", re.IGNORECASE)

    for raw in raw_items:
        p = Path(raw).resolve()
        if not p.exists():
            continue
        if p.is_file() and p.suffix.lower() in allowed:
            key = str(p).lower()
            if key not in seen:
                seen.add(key)
                files.append(p)
                if out_parent is None:
                    out_parent = p.parent
        elif p.is_dir():
            if fallback_dir is None:
                fallback_dir = p
            added_from_dir = False
            for f in sorted(p.iterdir(), key=lambda x: _natural_key(x.name)):
                if (
                    f.is_file()
                    and f.suffix.lower() in allowed
                    and not f.name.startswith("~$")
                    and "_流水线产出" not in f.stem
                    and not blankbak_pat.search(f.stem)
                    and not (exclude_formatted and formatted_pat.search(f.stem))
                    and not (exclude_sanitized and sanitized_pat.search(f.stem))
                    and not (merge_excl_pat and merge_excl_pat.fullmatch(f.name))
                ):
                    key = str(f.resolve()).lower()
                    if key not in seen:
                        seen.add(key)
                        files.append(f.resolve())
                        added_from_dir = True
            if added_from_dir and out_parent is None:
                out_parent = p
    return files, (out_parent or fallback_dir or Path.cwd())


def _extract_output_path(res: Dict[str, Any]) -> str:
    data = res.get("data")
    if isinstance(data, str):
        return data.strip()
    if isinstance(data, dict):
        return str(data.get("output_path") or data.get("output_dir") or "").strip()
    return ""


def _opt_or_default(opts: Dict[str, Any], key: str, default: Any) -> Any:
    val = opts.get(key)
    if val is None or (isinstance(val, str) and not val.strip()):
        return default
    return val


def _opt_bool(opts: Dict[str, Any], key: str, default: bool) -> bool:
    if key not in opts:
        return default
    val = opts.get(key)
    if val is None:
        return default
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return bool(val)
    s = str(val).strip().lower()
    if not s:
        return default
    if s in ("0", "false", "no", "off", "n"):
        return False
    if s in ("1", "true", "yes", "on", "y"):
        return True
    return default


_SAFE_URI_RE = re.compile(
    r"^(?:(?:https?|ftp)://[^\s\x00-\x1f\x7f]|(?:mailto|tel):[^\s\x00-\x1f\x7f])[^\x00-\x1f\x7f]*$",
    re.IGNORECASE,
)


def _is_safe_uri(uri: str) -> bool:
    return isinstance(uri, str) and bool(_SAFE_URI_RE.match(uri.strip()))


def _escape_pdf_uri_for_insert_link(uri: str) -> str:
    """
    转义 PyMuPDF page.insert_link 拼接 PDF 字面量字符串时的特殊字符，
    并规避 getLinkText 内 `.replace('/Link', ...)` 误改 URL 中 '/Link' 子串及 PDF 动作注入风险。
    """
    return (
        uri.replace("\\", "\\\\")
        .replace("(", "\\(")
        .replace(")", "\\)")
        .replace("/Link", "/\\114ink")
    )


def _collect_outline_uris(doc) -> List[str]:
    """按与 doc.get_toc() 一致的先序遍历收集大纲节点 URI，供 doc.resolve_link 精准解析命名目标与视图。"""
    uris: List[str] = []
    try:
        root = getattr(doc, "outline", None)
    except Exception:
        return uris

    def _is_valid_node(n) -> bool:
        if n is None:
            return False
        inner = getattr(n, "this", None)
        return bool(inner is not None and getattr(inner, "m_internal", None))

    if not _is_valid_node(root):
        return uris

    stack = [root]
    visited = 0
    while stack and visited < 50000:
        node = stack.pop()
        if not _is_valid_node(node):
            continue
        visited += 1
        uris.append(str(getattr(node, "uri", None) or ""))
        nxt = getattr(node, "next", None)
        if _is_valid_node(nxt):
            stack.append(nxt)
        down = getattr(node, "down", None)
        if _is_valid_node(down):
            stack.append(down)
    return uris


def _resolve_internal_target(
    doc,
    page_count: int,
    page_sizes: List[Tuple[float, float]],
    named_dests: Dict[str, Any],
    uri: str = "",
    dest_dict: Optional[Dict[str, Any]] = None,
    fallback_page_1based: int = -1,
) -> Tuple[int, Optional[Tuple[float, float]]]:
    """
    统一解析 LINK_GOTO / LINK_NAMED（含 Word/WPS 导出的命名目标、/FitH、/Fit、/XYZ null Y null 等），
    返回 (0-based target_page 或 -1, 可选视觉坐标系 to=(x, y))。
    """
    target_idx = -1
    to_pt: Optional[Tuple[float, float]] = None
    dest = dest_dict if isinstance(dest_dict, dict) else {}

    def _clamp_visual_pt(px_raw: Any, py_raw: Any, p_idx: int) -> Optional[Tuple[float, float]]:
        dst_w, dst_h = page_sizes[p_idx]
        try:
            px = float(px_raw)
        except (TypeError, ValueError):
            px = float("nan")
        try:
            py = float(py_raw)
        except (TypeError, ValueError):
            py = float("nan")
        if not math.isfinite(py):
            return None
        if not math.isfinite(px):
            px = 0.0
        if -10.0 <= px <= dst_w + 10.0 and -10.0 <= py <= dst_h + 10.0:
            return (max(0.0, min(dst_w, px)), max(0.0, min(dst_h, py)))
        return None

    # 1) 优先用 MuPDF 原生 resolve_link 解析内部锚点（精确处理命名目标、/FitH、/XYZ 及坐标系翻转）
    candidate_uris: List[str] = []
    if uri and uri.startswith("#"):
        candidate_uris.append(uri)
    nd_name = dest.get("nameddest")
    if isinstance(nd_name, str) and nd_name.strip():
        candidate_uris.append(f"#nameddest={nd_name.strip()}")

    for cand_u in candidate_uris:
        try:
            r_pno, rx, ry = doc.resolve_link(cand_u)
            if isinstance(r_pno, int) and not isinstance(r_pno, bool) and 0 <= r_pno < page_count:
                target_idx = r_pno
                to_pt = _clamp_visual_pt(rx, ry, target_idx)
                break
        except Exception:
            continue

    # 2) 回退：从 dest['page']（int 0-based 或数字字符串 1-based）、named_dests 字典或 fallback_page_1based 解析页码
    if target_idx < 0:
        raw_p = dest.get("page")
        if isinstance(raw_p, int) and not isinstance(raw_p, bool) and 0 <= raw_p < page_count:
            target_idx = raw_p
        elif isinstance(raw_p, str) and raw_p.strip().isdigit():
            p1 = int(raw_p.strip())
            if 1 <= p1 <= page_count:
                target_idx = p1 - 1
        elif isinstance(nd_name, str) and nd_name.strip() and named_dests:
            key = nd_name.strip()
            nd_info = named_dests.get(key) or named_dests.get(f"/{key}") or named_dests.get(key.lstrip("/"))
            if isinstance(nd_info, dict):
                np = nd_info.get("page")
                if isinstance(np, int) and not isinstance(np, bool) and 0 <= np < page_count:
                    target_idx = np
        if target_idx < 0 and isinstance(fallback_page_1based, int) and not isinstance(fallback_page_1based, bool):
            if 1 <= fallback_page_1based <= page_count:
                target_idx = fallback_page_1based - 1

    # 3) 若 resolve_link 未给出坐标且 dest 含非 nameddest 的直接 visual Point，则读取之
    if target_idx >= 0 and to_pt is None and not nd_name:
        pt = dest.get("to")
        if pt is not None and hasattr(pt, "x") and hasattr(pt, "y"):
            to_pt = _clamp_visual_pt(pt.x, pt.y, target_idx)

    return target_idx, to_pt


def _extract_pdf_structure(pdf_path: Path) -> Optional[Dict[str, Any]]:
    """
    提取原 PDF 的目录书签树（TOC）与正文页内可点击跳转链接（LINK_GOTO / LINK_NAMED / LINK_URI），
    以便在流水线经历「PDF 转图片 → 图片合成 PDF」后自动无损还原。
    """
    try:
        import fitz

        with fitz.open(str(pdf_path)) as doc:
            if getattr(doc, "needs_pass", False):
                return None
            page_count = len(doc)
            if page_count == 0:
                return None

            page_sizes: List[Tuple[float, float]] = [
                (max(float(p.rect.width), 1e-6), max(float(p.rect.height), 1e-6))
                for p in doc
            ]
            try:
                named_dests = doc.resolve_names() or {}
            except Exception:
                named_dests = {}

            raw_toc = doc.get_toc(simple=False) or []
            outline_uris = _collect_outline_uris(doc) if raw_toc else []
            toc_entries: List[Dict[str, Any]] = []
            for idx, item in enumerate(raw_toc):
                if not isinstance(item, (list, tuple)) or len(item) < 3:
                    continue
                raw_lvl = item[0]
                if isinstance(raw_lvl, bool):
                    lvl = 1
                else:
                    try:
                        lvl = max(1, int(raw_lvl))
                    except (TypeError, ValueError):
                        lvl = 1
                title = str(item[1] or "")
                raw_p1 = item[2]
                if isinstance(raw_p1, bool):
                    page_1based = -1
                else:
                    try:
                        page_1based = int(raw_p1)
                    except (TypeError, ValueError):
                        page_1based = -1
                dest = item[3] if len(item) >= 4 and isinstance(item[3], dict) else {}
                ol_uri = outline_uris[idx] if idx < len(outline_uris) else ""

                default_kind = fitz.LINK_GOTO if 1 <= page_1based <= page_count else fitz.LINK_NONE
                raw_kind = dest.get("kind", default_kind)
                if isinstance(raw_kind, bool):
                    kind = default_kind
                else:
                    try:
                        kind = int(raw_kind)
                    except (TypeError, ValueError):
                        kind = default_kind

                entry: Dict[str, Any] = {"lvl": lvl, "title": title, "kind": fitz.LINK_NONE, "page": -1}

                if kind in (fitz.LINK_GOTO, fitz.LINK_NAMED):
                    target_idx, to_pt = _resolve_internal_target(
                        doc,
                        page_count,
                        page_sizes,
                        named_dests,
                        uri=ol_uri,
                        dest_dict=dest,
                        fallback_page_1based=page_1based,
                    )
                    if 0 <= target_idx < page_count:
                        entry["kind"] = fitz.LINK_GOTO
                        entry["page"] = target_idx + 1
                        if to_pt is not None:
                            entry["to"] = to_pt
                        zoom = dest.get("zoom")
                        if (
                            isinstance(zoom, (int, float))
                            and not isinstance(zoom, bool)
                            and math.isfinite(float(zoom))
                            and float(zoom) >= 0.0
                        ):
                            entry["zoom"] = float(zoom)
                elif kind == fitz.LINK_URI:
                    uri = str(dest.get("uri") or "").strip()
                    if _is_safe_uri(uri):
                        entry["kind"] = fitz.LINK_URI
                        entry["uri"] = uri
                elif kind != fitz.LINK_NONE and 1 <= page_1based <= page_count:
                    entry["kind"] = fitz.LINK_GOTO
                    entry["page"] = page_1based

                for bkey in ("collapse", "bold", "italic"):
                    if bkey in dest and isinstance(dest[bkey], bool):
                        entry[bkey] = dest[bkey]
                color = dest.get("color")
                if isinstance(color, (list, tuple)) and len(color) == 3:
                    try:
                        rgb = tuple(float(c) for c in color)
                        if all(math.isfinite(c) and 0.0 <= c <= 1.0 for c in rgb):
                            entry["color"] = rgb
                    except (TypeError, ValueError):
                        pass

                toc_entries.append(entry)

            page_links: Dict[int, List[Dict[str, Any]]] = {}
            for p_idx in range(page_count):
                page = doc[p_idx]
                p_rect = page.rect
                old_src_w, old_src_h = page_sizes[p_idx]
                extracted_links: List[Dict[str, Any]] = []

                ln = getattr(page, "first_link", None)
                while ln is not None:
                    try:
                        dest_obj = ln.dest
                        kind = dest_obj.kind if dest_obj is not None else fitz.LINK_NONE
                        fr = fitz.Rect(ln.rect) & p_rect
                        if (
                            fr.is_empty
                            or not all(math.isfinite(v) for v in (fr.x0, fr.y0, fr.x1, fr.y1))
                            or fr.width <= 0.5
                            or fr.height <= 0.5
                        ):
                            ln = ln.next
                            continue

                        from_box = (
                            max(0.0, min(old_src_w, float(fr.x0))),
                            max(0.0, min(old_src_h, float(fr.y0))),
                            max(0.0, min(old_src_w, float(fr.x1))),
                            max(0.0, min(old_src_h, float(fr.y1))),
                        )

                        if kind in (fitz.LINK_GOTO, fitz.LINK_NAMED) and not getattr(ln, "is_external", False):
                            ln_uri = str(getattr(ln, "uri", None) or "")
                            fallback_dest: Dict[str, Any] = {}
                            if dest_obj is not None:
                                dp = getattr(dest_obj, "page", -1)
                                if isinstance(dp, int) and not isinstance(dp, bool) and 0 <= dp < page_count:
                                    fallback_dest["page"] = dp
                                dlt = getattr(dest_obj, "lt", None)
                                if kind == fitz.LINK_GOTO and dlt is not None:
                                    fallback_dest["to"] = dlt
                            target_idx, to_pt = _resolve_internal_target(
                                doc,
                                page_count,
                                page_sizes,
                                named_dests,
                                uri=ln_uri,
                                dest_dict=fallback_dest,
                            )
                            if 0 <= target_idx < page_count:
                                link_rec: Dict[str, Any] = {
                                    "kind": fitz.LINK_GOTO,
                                    "from": from_box,
                                    "page": target_idx,
                                }
                                if to_pt is not None:
                                    link_rec["to"] = to_pt
                                if kind == fitz.LINK_GOTO and dest_obj is not None:
                                    flags = int(getattr(dest_obj, "flags", 0) or 0)
                                    zoom = getattr(dest_obj, "zoom", None)
                                    if (
                                        (flags & getattr(fitz, "LINK_FLAG_R_IS_ZOOM", 4))
                                        and isinstance(zoom, (int, float))
                                        and not isinstance(zoom, bool)
                                        and math.isfinite(float(zoom))
                                        and float(zoom) >= 0.0
                                    ):
                                        link_rec["zoom"] = float(zoom)
                                extracted_links.append(link_rec)
                        elif kind == fitz.LINK_URI:
                            uri = str(getattr(ln, "uri", None) or "").strip()
                            if _is_safe_uri(uri):
                                extracted_links.append({
                                    "kind": fitz.LINK_URI,
                                    "from": from_box,
                                    "uri": uri,
                                })
                    except Exception:
                        pass
                    ln = ln.next

                if extracted_links:
                    page_links[p_idx] = extracted_links

            if not toc_entries and not page_links:
                return None

            return {
                "page_count": page_count,
                "page_sizes": page_sizes,
                "toc": toc_entries,
                "page_links": page_links,
            }
    except Exception:
        return None


def _restore_pdf_structure(pdf_path: Path, snapshot: Optional[Dict[str, Any]]) -> Tuple[int, int]:
    """
    将暂存的目录书签树（TOC）与页内跳转链接按页面比例无损回写至重建后的 PDF。
    返回 (实际还原书签条数, 实际还原页内链接数)。
    """
    if not snapshot or not pdf_path.is_file():
        return 0, 0

    try:
        import fitz

        old_count = int(snapshot.get("page_count") or 0)
        old_sizes: List[Tuple[float, float]] = list(snapshot.get("page_sizes") or [])
        toc_entries: List[Dict[str, Any]] = list(snapshot.get("toc") or [])
        page_links: Dict[int, List[Dict[str, Any]]] = dict(snapshot.get("page_links") or {})
        if not toc_entries and not page_links:
            return 0, 0

        tmp_fd, tmp_name = tempfile.mkstemp(prefix=".st_", suffix=".pdf", dir=str(pdf_path.parent))
        os.close(tmp_fd)
        tmp_out = Path(tmp_name)
        restored_toc = 0
        restored_links = 0
        try:
            with fitz.open(str(pdf_path)) as doc:
                new_count = len(doc)
                if new_count == 0:
                    return 0, 0
                new_sizes = [
                    (max(float(p.rect.width), 1e-6), max(float(p.rect.height), 1e-6))
                    for p in doc
                ]

                def _scale_pt(pt_xy: Tuple[float, float], p_idx: int) -> "fitz.Point":
                    old_w, old_h = old_sizes[p_idx] if p_idx < len(old_sizes) else new_sizes[p_idx]
                    new_w, new_h = new_sizes[p_idx]
                    sx = new_w / max(old_w, 1e-6)
                    sy = new_h / max(old_h, 1e-6)
                    return fitz.Point(
                        max(0.0, min(new_w, float(pt_xy[0]) * sx)),
                        max(0.0, min(new_h, float(pt_xy[1]) * sy)),
                    )

                def _scale_rect(box: Tuple[float, float, float, float], p_idx: int) -> "fitz.Rect":
                    old_w, old_h = old_sizes[p_idx] if p_idx < len(old_sizes) else new_sizes[p_idx]
                    new_w, new_h = new_sizes[p_idx]
                    sx = new_w / max(old_w, 1e-6)
                    sy = new_h / max(old_h, 1e-6)
                    r = fitz.Rect(
                        float(box[0]) * sx,
                        float(box[1]) * sy,
                        float(box[2]) * sx,
                        float(box[3]) * sy,
                    )
                    return r & doc[p_idx].rect

                if toc_entries:
                    rich_toc: List[List[Any]] = []
                    prev_lvl = 0
                    # PyMuPDF set_toc 将 dest['collapse'] 解释为「当前节点是否被父级折叠」，
                    # 与 get_toc(simple=False) 挂在父节点上的 collapse 语义相反，需通过父栈传播并配合 collapse=0
                    parent_stack: List[Tuple[int, bool]] = []
                    for entry in toc_entries:
                        raw_lvl = entry.get("lvl", 1)
                        if isinstance(raw_lvl, bool):
                            raw_lvl_int = 1
                        else:
                            try:
                                raw_lvl_int = max(1, int(raw_lvl or 1))
                            except (TypeError, ValueError):
                                raw_lvl_int = 1
                        lvl = 1 if prev_lvl == 0 else max(1, min(prev_lvl + 1, raw_lvl_int))
                        prev_lvl = lvl

                        while parent_stack and parent_stack[-1][0] >= lvl:
                            parent_stack.pop()

                        title = str(entry.get("title") or "")
                        kind = entry.get("kind", fitz.LINK_NONE)
                        raw_p1 = entry.get("page", -1)
                        if isinstance(raw_p1, bool):
                            page_1based = -1
                        else:
                            try:
                                page_1based = int(raw_p1) if raw_p1 is not None else -1
                            except (TypeError, ValueError):
                                page_1based = -1

                        dest: Dict[str, Any] = {}
                        if kind == fitz.LINK_GOTO and page_1based >= 1:
                            clamped_p = min(new_count, page_1based)
                            p_idx = clamped_p - 1
                            dest["kind"] = fitz.LINK_GOTO
                            dest["page"] = p_idx
                            if "to" in entry and page_1based <= new_count and new_count == old_count:
                                dest["to"] = _scale_pt(entry["to"], p_idx)
                            z = entry.get("zoom")
                            if isinstance(z, (int, float)) and not isinstance(z, bool) and math.isfinite(float(z)) and float(z) >= 0.0:
                                dest["zoom"] = float(z)
                            page_out = clamped_p
                        elif kind == fitz.LINK_URI and _is_safe_uri(str(entry.get("uri") or "")):
                            dest["kind"] = fitz.LINK_URI
                            dest["uri"] = str(entry["uri"]).strip()
                            page_out = -1
                        else:
                            dest["kind"] = fitz.LINK_NONE
                            page_out = -1

                        if parent_stack and parent_stack[-1][1]:
                            dest["collapse"] = True
                        for style_key in ("bold", "italic", "color"):
                            if style_key in entry and entry[style_key] is not None:
                                dest[style_key] = entry[style_key]

                        parent_stack.append((lvl, entry.get("collapse") is True))
                        rich_toc.append([lvl, title, page_out, dest])

                    try:
                        doc.set_toc(rich_toc, collapse=0)
                        restored_toc = len(rich_toc)
                    except Exception:
                        # 兜底降级为三元组简单书签，确保异常扩展属性不会导致全部书签丢失或阻断后续链接还原
                        try:
                            simple_toc: List[List[Any]] = []
                            s_prev = 0
                            for entry in toc_entries:
                                raw_p1 = entry.get("page", -1)
                                if isinstance(raw_p1, bool) or raw_p1 is None:
                                    continue
                                try:
                                    p1 = int(raw_p1)
                                except (TypeError, ValueError):
                                    continue
                                if p1 >= 1:
                                    clamped_p = min(new_count, p1)
                                    raw_lvl = entry.get("lvl", 1)
                                    raw_lvl_int = 1 if isinstance(raw_lvl, bool) else max(1, int(raw_lvl or 1))
                                    s_lvl = 1 if s_prev == 0 else max(1, min(s_prev + 1, raw_lvl_int))
                                    s_prev = s_lvl
                                    simple_toc.append([s_lvl, str(entry.get("title") or ""), clamped_p])
                            if simple_toc:
                                doc.set_toc(simple_toc, collapse=0)
                                restored_toc = len(simple_toc)
                        except Exception:
                            pass

                if page_links and new_count == old_count:
                    for p_idx, links in page_links.items():
                        if not isinstance(p_idx, int) or isinstance(p_idx, bool) or not (0 <= p_idx < new_count):
                            continue
                        page = doc[p_idx]
                        for lnk in links:
                            try:
                                scaled_from = _scale_rect(lnk["from"], p_idx)
                                if scaled_from.is_empty or scaled_from.width <= 0.5 or scaled_from.height <= 0.5:
                                    continue
                                before_cnt = len(page.annot_xrefs())
                                if lnk.get("kind") == fitz.LINK_GOTO:
                                    raw_t = lnk.get("page")
                                    if not isinstance(raw_t, int) or isinstance(raw_t, bool) or not (0 <= raw_t < new_count):
                                        continue
                                    payload: Dict[str, Any] = {
                                        "kind": fitz.LINK_GOTO,
                                        "from": scaled_from,
                                        "page": raw_t,
                                    }
                                    if "to" in lnk and lnk["to"] is not None:
                                        payload["to"] = _scale_pt(lnk["to"], raw_t)
                                    z = lnk.get("zoom")
                                    if isinstance(z, (int, float)) and not isinstance(z, bool) and math.isfinite(float(z)) and float(z) >= 0.0:
                                        payload["zoom"] = float(z)
                                    page.insert_link(payload)
                                    if len(page.annot_xrefs()) > before_cnt:
                                        restored_links += 1
                                elif lnk.get("kind") == fitz.LINK_URI:
                                    raw_uri = str(lnk.get("uri") or "").strip()
                                    if not _is_safe_uri(raw_uri):
                                        continue
                                    page.insert_link({
                                        "kind": fitz.LINK_URI,
                                        "from": scaled_from,
                                        "uri": _escape_pdf_uri_for_insert_link(raw_uri),
                                    })
                                    if len(page.annot_xrefs()) > before_cnt:
                                        restored_links += 1
                            except Exception:
                                continue

                if restored_toc > 0 or restored_links > 0:
                    try:
                        doc.save(str(tmp_out), deflate=True, garbage=2)
                    except Exception:
                        doc.save(str(tmp_out))

            if (restored_toc > 0 or restored_links > 0) and tmp_out.is_file() and tmp_out.stat().st_size > 0:
                os.replace(str(tmp_out), str(pdf_path))
                return restored_toc, restored_links
            return 0, 0
        finally:
            try:
                if tmp_out.exists():
                    tmp_out.unlink()
            except OSError:
                pass
    except Exception as err:
        bridge.update_terminal(f"  ├─ ⚠️ 还原原 PDF 书签/链接时跳过异常: {err}")
        return 0, 0


def _validate_step_sequence(step_list: Sequence[str], inputs: Sequence[Path]) -> str:
    """在执行重型步骤前预检明显断链或倒置的步骤组合（如 pdf2img 后漏选 img2pdf、word2pdf 后再接 wordformat）。"""
    pdf_downstream = {"unlock", "pdfclean", "rmblank", "pdfmerge", "watermark", "ocr", "compress", "sanitize"}
    has_pdf_input = any(p.suffix.lower() == ".pdf" for p in inputs)
    has_office_input = any(p.suffix.lower() in {".doc", ".docx", ".xls", ".xlsx"} for p in inputs)
    has_word_in_flow = any(p.suffix.lower() in {".doc", ".docx"} for p in inputs)
    has_legacy_doc_in_flow = any(p.suffix.lower() == ".doc" for p in inputs)

    has_pdf_in_flow = has_pdf_input
    has_img_dir_in_flow = False
    seen_word2pdf = False
    for idx, step_id in enumerate(step_list):
        if step_id == "wordformat":
            if seen_word2pdf:
                return "步骤顺序冲突：「Word 排版规整」位于「Office 转 PDF」之后，Word 文档已转为 PDF，请将其置于「Office 转 PDF」之前"
            if has_img_dir_in_flow and not has_word_in_flow:
                return "步骤顺序冲突：「Word 排版规整」无法处理「PDF 转图片」生成的图片目录，请将其置于「PDF 转图片」之前或取消勾选"
            has_legacy_doc_in_flow = False
        elif step_id == "word2pdf":
            seen_word2pdf = True
            has_word_in_flow = False
            has_legacy_doc_in_flow = False
            if has_office_input:
                has_pdf_in_flow = True
        elif step_id == "pdf2img":
            if has_pdf_in_flow:
                has_img_dir_in_flow = True
                has_pdf_in_flow = False
        elif step_id == "img2pdf":
            has_img_dir_in_flow = False
            has_pdf_in_flow = True
        elif step_id == "sanitize" and has_legacy_doc_in_flow and not has_img_dir_in_flow:
            return (
                "步骤组合冲突：「标书脱敏清理」仅支持 .docx 与 .pdf，不支持旧版 .doc。"
                "请先在其前添加「Word 排版规整」或「Office 转 PDF」转换旧版 .doc"
            )
        elif step_id in pdf_downstream and has_img_dir_in_flow:
            step_label = SUPPORTED_PIPELINE_STEPS.get(step_id, step_id)
            if "img2pdf" in step_list[idx + 1:]:
                return (
                    f"步骤顺序冲突：「{step_label}」位于「PDF 转图片」与「图片合成 PDF」之间，"
                    f"请将其置于「PDF 转图片」之前或「图片合成 PDF」之后"
                )
            return (
                f"步骤组合冲突：在「PDF 转图片」之后启用了「{step_label}」，"
                f"但未勾选「图片合成 PDF」将图片重新合回 PDF"
            )
    return ""


def _validate_pipeline_options(step_list: Sequence[str], opts: Dict[str, Any]) -> None:
    """在执行耗时的上游步骤前统一校验下游步骤关键参数，避免跑完半程才因参数无效中止。"""
    if "watermark" in step_list:
        wm_mode = str(_opt_or_default(opts, "wm_mode", "pagenum")).strip().lower()
        if wm_mode not in ("text", "image", "pagenum"):
            raise ValueError(f"流水线水印模式无效: {wm_mode}")
        raw_wm_text = opts.get("wm_text")
        wm_text = ("内部资料" if raw_wm_text is None else str(raw_wm_text)).strip()
        add_pn = _opt_bool(opts, "wm_add_page_num", True)
        do_pn = add_pn or wm_mode == "pagenum"

        raw_skip = _opt_or_default(opts, "wm_skip_pages", 0)
        if isinstance(raw_skip, bool):
            raise ValueError("流水线水印跳过前 N 页必须为有效非负整数")
        try:
            sp_f = float(raw_skip)
            if not math.isfinite(sp_f) or not sp_f.is_integer() or not (0 <= int(sp_f) <= 500):
                raise ValueError("out of range")
        except (TypeError, ValueError, OverflowError):
            raise ValueError("流水线水印跳过前 N 页必须为 0 ~ 500 之间的整数")

        if wm_mode == "text" and not wm_text and not add_pn:
            raise ValueError("流水线文字水印内容不能为空（或开启「同时添加页码」）")
        if wm_mode == "image":
            raw_img = str(opts.get("wm_image_path") or "").strip()
            if not raw_img:
                raise ValueError("流水线图片水印未选择水印图片文件")
            if not Path(raw_img).resolve().is_file():
                raise ValueError(f"流水线水印图片文件不存在: {raw_img}")

        if wm_mode != "pagenum":
            for lbl, key, lo, hi, default in (
                ("水印透明度", "wm_opacity", 0.03, 1.0, 0.16),
                ("水印角度", "wm_angle", -180.0, 180.0, 35.0),
            ):
                val = _opt_or_default(opts, key, default)
                if isinstance(val, bool):
                    raise ValueError(f"流水线{lbl}格式无效")
                try:
                    fv = float(val)
                except (TypeError, ValueError, OverflowError):
                    raise ValueError(f"流水线{lbl}格式无效")
                if not (math.isfinite(fv) and lo <= fv <= hi):
                    raise ValueError(f"流水线{lbl}必须在 {lo} ~ {hi} 之间")
            if wm_mode == "text":
                fs_raw = _opt_or_default(opts, "wm_font_size", 30)
                if isinstance(fs_raw, bool):
                    raise ValueError("流水线水印字号格式无效")
                try:
                    fs_f = float(fs_raw)
                except (TypeError, ValueError, OverflowError):
                    raise ValueError("流水线水印字号格式无效")
                if not (math.isfinite(fs_f) and 8 <= int(fs_f) <= 140):
                    raise ValueError("流水线水印字号必须在 8 ~ 140 之间")

        if do_pn:
            sn_raw = _opt_or_default(opts, "wm_start_num", 1)
            pn_fs_raw = _opt_or_default(opts, "wm_pn_font_size", 10.5)
            if isinstance(sn_raw, bool) or isinstance(pn_fs_raw, bool):
                raise ValueError("流水线页码起始值或字号格式无效")
            try:
                sn_f = float(sn_raw)
                pn_f = float(pn_fs_raw)
            except (TypeError, ValueError, OverflowError):
                raise ValueError("流水线页码起始值或字号格式无效")
            if not (math.isfinite(sn_f) and sn_f.is_integer() and int(sn_f) >= 1):
                raise ValueError("流水线起始页码必须为大于等于 1 的整数")
            if not (math.isfinite(pn_f) and 6.0 <= pn_f <= 36.0):
                raise ValueError("流水线页码字号必须在 6 ~ 36 磅之间")

    if "compress" in step_list:
        comp_unit = str(_opt_or_default(opts, "comp_unit", "MB")).strip().upper()
        if comp_unit not in ("KB", "MB"):
            raise ValueError("流水线压缩目标单位仅支持 KB 或 MB")
        comp_size = _opt_or_default(opts, "comp_size", 20)
        if isinstance(comp_size, bool):
            raise ValueError("流水线压缩目标体积格式无效")
        try:
            cs_f = float(comp_size)
        except (TypeError, ValueError, OverflowError):
            raise ValueError("流水线压缩目标体积格式无效")
        if not (math.isfinite(cs_f) and cs_f > 0):
            raise ValueError("流水线压缩目标体积必须大于 0")

    if "sanitize" in step_list:
        any_san = (
            _opt_bool(opts, "san_clear_meta", True)
            or _opt_bool(opts, "san_accept_rev", True)
            or _opt_bool(opts, "san_rm_comments", True)
            or _opt_bool(opts, "san_rm_pdf_annots", True)
        )
        if not any_san:
            raise ValueError("流水线「标书脱敏清理」至少需开启 1 项清理选项")


def _resolve_word_format_config(opts: Dict[str, Any]) -> Dict[str, Any]:
    """统一解析并前置校验流水线中的 Word 排版配置，避免重型前序步骤跑完才暴露无效配置。"""
    import core_word_format

    raw_cfg = opts.get("word_format_config")
    if raw_cfg is not None:
        if not isinstance(raw_cfg, dict):
            raise ValueError("word_format_config 必须为字典配置对象")
        wf_cfg = dict(raw_cfg)
        if "preset" not in wf_cfg and opts.get("wfmt_preset"):
            wf_cfg["preset"] = str(_opt_or_default(opts, "wfmt_preset", "tender"))
    else:
        wf_cfg = {
            "preset": str(_opt_or_default(opts, "wfmt_preset", "tender")),
            "format_body": _opt_bool(opts, "wfmt_format_body", False),
            "detect_fake_headings": _opt_bool(opts, "wfmt_detect_fake", False),
        }

    norm = core_word_format._normalize_config(wf_cfg)
    any_h = any(h["enabled"] for h in norm["headings"].values())
    if (
        not any_h
        and not norm["body"]["enabled"]
        and not norm["tables"]["enabled"]
        and not norm["images"]["enabled"]
        and not norm["header_footer"]["enabled"]
        and not norm["update_fields"]
    ):
        raise ValueError("Word 排版配置未启用任何排版规整项，请在「Word 排版规整」面板开启至少一项或改选内置预设")
    return wf_cfg


def _run_step_on_file(step_id: str, file_path: Path, opts: Dict[str, Any]) -> Tuple[Path, bool]:
    """在隔离工作目录内对单个文件执行指定步骤，返回 (新文件/目录路径, 是否实际执行)。"""
    if file_path.is_dir():
        bridge.update_terminal(
            f"  ├─ 跳过不适用「{SUPPORTED_PIPELINE_STEPS.get(step_id, step_id)}」的目录项: {file_path.name}"
        )
        return file_path, False

    ext = file_path.suffix.lower()
    allowed_exts = _STEP_SUPPORTED_EXTS.get(step_id, set())
    if allowed_exts and ext not in allowed_exts:
        bridge.update_terminal(
            f"  ├─ 跳过不适用「{SUPPORTED_PIPELINE_STEPS.get(step_id, step_id)}」的文件: {file_path.name}"
        )
        return file_path, False

    if step_id == "unlock":
        import core_unlock
        res = core_unlock.run_unlock(
            str(file_path),
            str(opts.get("unlock_pwd") or ""),
            True,
            True,
            0,
            True,
        )
    elif step_id == "wordformat":
        import core_word_format
        wf_cfg = opts.get("_resolved_word_format_config")
        if not isinstance(wf_cfg, dict):
            wf_cfg = _resolve_word_format_config(opts)
        res = core_word_format.run_word_format(str(file_path), wf_cfg)
    elif step_id == "pdf2img":
        import core_pdf2img
        res = core_pdf2img.run_pdf2img(
            str(file_path),
            _opt_or_default(opts, "p2i_edge", 2048),
            _opt_or_default(opts, "p2i_quality", 90),
        )
    elif step_id == "pdfclean":
        import core_pdf_cleaner
        res = core_pdf_cleaner.run_pdf_cleaner(str(file_path))
    elif step_id == "rmblank":
        import core_blank_page
        res = core_blank_page.run_rm_blank(str(file_path), detect_scanned_blank=_opt_bool(opts, "rmblank_scanned", False))
    elif step_id == "watermark":
        import core_pdf_watermark
        raw_wm_text = opts.get("wm_text")
        wm_text = "内部资料" if raw_wm_text is None else str(raw_wm_text)
        res = core_pdf_watermark.run_pdf_watermark(
            str(file_path),
            mode=str(_opt_or_default(opts, "wm_mode", "pagenum")),
            text=wm_text,
            image_path=str(opts.get("wm_image_path") or ""),
            opacity=_opt_or_default(opts, "wm_opacity", 0.16),
            font_size=_opt_or_default(opts, "wm_font_size", 30),
            angle=_opt_or_default(opts, "wm_angle", 35),
            color_hex=str(_opt_or_default(opts, "wm_color", "#64748b")),
            tiled=_opt_bool(opts, "wm_tiled", True),
            add_page_num=_opt_bool(opts, "wm_add_page_num", True),
            page_num_pos=str(_opt_or_default(opts, "wm_page_num_pos", "bottom_center")),
            page_num_fmt=str(_opt_or_default(opts, "wm_page_num_fmt", "第 {n} 页 / 共 {total} 页")),
            start_num=_opt_or_default(opts, "wm_start_num", 1),
            skip_first=_opt_bool(opts, "wm_skip_first", False),
            skip_pages=_opt_or_default(opts, "wm_skip_pages", 0),
            skip_watermark_on_skipped=_opt_bool(opts, "wm_skip_wm_on_skipped", False),
            stamp_position=str(_opt_or_default(opts, "wm_stamp_pos", "center")),
            page_num_font_size=_opt_or_default(opts, "wm_pn_font_size", 10.5),
            underlay=_opt_bool(opts, "wm_underlay", False),
        )
    elif step_id == "ocr":
        import core_ocr
        res = core_ocr.run_ocr(
            str(file_path),
            engine=str(_opt_or_default(opts, "ocr_engine", "rapidocr")),
            enhance_mode=str(_opt_or_default(opts, "ocr_enhance", "auto")),
            dpi=_opt_or_default(opts, "ocr_dpi", 220),
            skip_existing_text=_opt_bool(opts, "ocr_skip_text", False),
            auto_deskew=_opt_bool(opts, "ocr_deskew", False),
            detect_inverted=_opt_bool(opts, "ocr_invert", False),
            parallel=_opt_bool(opts, "ocr_parallel", True),
        )
    elif step_id == "compress":
        import core_compress
        res = core_compress.run_compress(
            str(file_path),
            _opt_or_default(opts, "comp_size", 20),
            str(_opt_or_default(opts, "comp_unit", "MB")),
            _opt_bool(opts, "comp_smart", True),
        )
    elif step_id == "sanitize":
        import core_tender_check
        san_cfg = {
            "clear_metadata": _opt_bool(opts, "san_clear_meta", True),
            "accept_revisions": _opt_bool(opts, "san_accept_rev", True),
            "remove_comments": _opt_bool(opts, "san_rm_comments", True),
            "remove_pdf_annotations": _opt_bool(opts, "san_rm_pdf_annots", True),
        }
        res = core_tender_check.run_tender_sanitize(str(file_path), san_cfg)
    else:
        raise ValueError(f"不支持的流水线步骤: {step_id}")

    status = res.get("status")
    if status == "cancelled":
        raise InterruptedError(res.get("msg") or "任务已由用户中止")
    if status not in ("success", "partial"):
        raise RuntimeError(res.get("msg") or f"步骤 {step_id} 执行失败")

    out_str = _extract_output_path(res)
    if out_str:
        out_p = Path(out_str)
        if out_p.is_file() or (step_id == "pdf2img" and out_p.is_dir()):
            return out_p, True
    # 某些工具如“原文件已不大于目标大小，无需压缩”或“空白页无需清理”直接沿用当前工作副本
    return file_path, True


def _publish_pipeline_item(
    final_wk: Path,
    target_parent: Path,
    orig_ref: Path,
    exact_name: bool,
    single_mode: bool,
) -> Path:
    if final_wk.is_dir():
        dir_name = f"{orig_ref.stem}_流水线图片" if single_mode else f"{orig_ref.stem}_images"
        dest_dir = new_output_directory(target_parent / dir_name)
        for child in sorted(final_wk.iterdir(), key=lambda x: _natural_key(x.name)):
            if child.is_file():
                shutil.copy2(child, dest_dir / child.name)
        return dest_dir

    if exact_name:
        desired = target_parent / orig_ref.name
    elif single_mode:
        desired = target_parent / f"{orig_ref.stem}_流水线产出{final_wk.suffix}"
    else:
        desired = target_parent / f"{orig_ref.stem}{final_wk.suffix}"
    return publish_output(final_wk, desired)


@bridge.expose
def run_pipeline(
    target_paths: Union[str, Sequence[str]],
    steps: Sequence[str],
    options: Dict[str, Any] = None,
) -> Dict[str, Any]:
    """
    自动化多步骤文档处理流水线：
    所有中间步骤均在临时隔离目录中执行，绝不修改用户原文件，完成后仅发布最终结果。
    """
    try:
        opts = options if isinstance(options, dict) else {}
        step_list = [str(s).strip().lower() for s in (steps or []) if str(s or "").strip()]
        if not step_list:
            return {"status": "error", "msg": "请至少选择 1 个流水线执行步骤"}
        invalid_steps = [s for s in step_list if s not in SUPPORTED_PIPELINE_STEPS]
        if invalid_steps:
            return {"status": "error", "msg": f"包含不支持的步骤: {', '.join(invalid_steps)}"}

        exclude_merge_stem = ""
        if "pdfmerge" in step_list:
            import core_pdf_merge
            safe_merge = core_pdf_merge._validate_output_name(str(opts.get("merge_name") or "流水线合并.pdf"))
            exclude_merge_stem = Path(safe_merge).stem

        inputs, out_parent = _collect_pipeline_inputs(
            target_paths,
            exclude_merge_stem=exclude_merge_stem,
            exclude_formatted=("wordformat" in step_list),
            exclude_sanitized=("sanitize" in step_list),
        )
        if not inputs:
            return {"status": "error", "msg": "未找到可处理的 PDF / Office / 图片文件"}

        seq_err = _validate_step_sequence(step_list, inputs)
        if seq_err:
            return {"status": "error", "msg": seq_err}

        run_opts = dict(opts)
        if "wordformat" in step_list:
            try:
                run_opts["_resolved_word_format_config"] = _resolve_word_format_config(run_opts)
            except ValueError as ve:
                return {"status": "error", "msg": str(ve)}
        try:
            _validate_pipeline_options(step_list, run_opts)
        except ValueError as ve:
            return {"status": "error", "msg": str(ve)}

        flow_desc = " → ".join(SUPPORTED_PIPELINE_STEPS[s] for s in step_list)
        bridge.update_terminal(f"▶ 启动自动化流水线 ({len(inputs)} 个文件): {flow_desc}")

        with tempfile.TemporaryDirectory(prefix=".pipeline_", dir=str(out_parent), ignore_cleanup_errors=True) as stage_root:
            stage_dir = Path(stage_root)
            # (orig_path, working_copy, exact_name, pdf_structure_snapshot)
            current_files: List[Tuple[Path, Path, bool, Optional[Dict[str, Any]]]] = []
            for idx, orig in enumerate(inputs):
                sub = stage_dir / f"in_{idx:03d}"
                sub.mkdir(parents=True, exist_ok=True)
                # 使用短中性工作文件名，彻底规避 Windows 260 字符 MAX_PATH 路径溢出
                copy_path = sub / f"d{orig.suffix.lower()}"
                shutil.copy2(orig, copy_path)
                current_files.append((orig, copy_path, False, None))

            total_steps = len(step_list)
            total_executed_steps = 0
            with bridge.progress_scope(0.0, 1.0):
                for step_idx, step_id in enumerate(step_list, 1):
                    if bridge.is_cancelled():
                        return {"status": "cancelled", "msg": f"流水线已中止（已执行 {step_idx - 1}/{total_steps} 步）"}

                    step_label = SUPPORTED_PIPELINE_STEPS[step_id]
                    step_prefix = f"步骤 {step_idx}/{total_steps}: {step_label}"
                    bridge.update_terminal(f"[*] 流水线步骤 ({step_idx}/{total_steps}): {step_label}")

                    with bridge.progress_scope((step_idx - 1) / total_steps, step_idx / total_steps, step_prefix):
                        bridge.update_progress(0, 1, step_prefix)

                        if step_id == "img2pdf":
                            import core_img2pdf

                            # 按队列原始顺序合并「同目录且连续出现」的零散图片，既保持多图合订又不打乱混排顺序
                            slots: List[Tuple[str, Any]] = []
                            for orig, wk, ex, pdf_meta in current_files:
                                if wk.is_dir():
                                    slots.append(("dir", (orig, wk, ex, pdf_meta)))
                                elif wk.is_file() and wk.suffix.lower() in _IMAGE_EXTS:
                                    pkey = str(orig.parent).lower()
                                    if slots and slots[-1][0] == "loose" and slots[-1][1][0] == pkey:
                                        slots[-1][1][1].append((orig, wk))
                                    else:
                                        slots.append(("loose", (pkey, [(orig, wk)])))
                                else:
                                    slots.append(("pass", (orig, wk, ex, pdf_meta)))

                            work_units = sum(1 for kind, _ in slots if kind in ("dir", "loose"))
                            if work_units == 0:
                                raise RuntimeError(
                                    "步骤「图片合成 PDF」未收到图片目录或图片文件（请先勾选「PDF 转图片」或直接导入图片）"
                                )

                            next_files: List[Tuple[Path, Path, bool, Optional[Dict[str, Any]]]] = []
                            unit_done = 0
                            loose_batch_idx = 0
                            for kind, payload in slots:
                                if bridge.is_cancelled():
                                    return {"status": "cancelled", "msg": "流水线已由用户中止"}
                                if kind == "pass":
                                    next_files.append(payload)
                                    continue

                                u_start = unit_done / work_units
                                u_end = (unit_done + 1) / work_units
                                with bridge.progress_scope(u_start, u_end):
                                    if kind == "dir":
                                        orig, wk, ex, pdf_meta = payload
                                        res = core_img2pdf.run_img2pdf(str(wk), False, True)
                                        if res.get("status") == "cancelled":
                                            return {"status": "cancelled", "msg": "流水线已由用户中止"}
                                        if res.get("status") not in ("success", "partial"):
                                            raise RuntimeError(res.get("msg") or "图片合成 PDF 步骤失败")
                                        out_pdf = Path(_extract_output_path(res))
                                        if not out_pdf.is_file():
                                            raise RuntimeError("图片合成 PDF 未能生成有效输出文件")
                                        if pdf_meta:
                                            r_toc, r_lnk = _restore_pdf_structure(out_pdf, pdf_meta)
                                            parts = []
                                            if r_toc > 0:
                                                parts.append(f"目录书签 {r_toc} 条")
                                            if r_lnk > 0:
                                                parts.append(f"页内跳转链接 {r_lnk} 处")
                                            if parts:
                                                bridge.update_terminal(
                                                    f"  └─ 已自动还原原 PDF {'、'.join(parts)} ({orig.stem})"
                                                )
                                        next_files.append((orig, out_pdf, ex, None))
                                    else:
                                        _pkey, group = payload
                                        parent_dir = group[0][0].parent
                                        batch_name = group[0][0].stem if len(group) == 1 else (parent_dir.name or "图片合订")
                                        img_stage = stage_dir / f"s{step_idx}_i2p_{loose_batch_idx:03d}" / "b"
                                        loose_batch_idx += 1
                                        img_stage.mkdir(parents=True, exist_ok=True)
                                        for img_i, (orig_img, wk_img) in enumerate(group, 1):
                                            shutil.copy2(wk_img, img_stage / f"{img_i:05d}{orig_img.suffix.lower()}")
                                        res = core_img2pdf.run_img2pdf(str(img_stage), False, True)
                                        if res.get("status") == "cancelled":
                                            return {"status": "cancelled", "msg": "流水线已由用户中止"}
                                        if res.get("status") not in ("success", "partial"):
                                            raise RuntimeError(res.get("msg") or "图片合成 PDF 步骤失败")
                                        out_pdf = Path(_extract_output_path(res))
                                        if not out_pdf.is_file():
                                            raise RuntimeError("图片合成 PDF 未能生成有效输出文件")
                                        next_files.append((parent_dir / f"{batch_name}.pdf", out_pdf, False, None))
                                unit_done += 1

                            total_executed_steps += 1
                            current_files = next_files
                        elif step_id == "pdfmerge":
                            import core_pdf_merge
                            pdf_items = [item for item in current_files if item[1].is_file() and item[1].suffix.lower() == ".pdf"]
                            non_pdf_items = [item for item in current_files if not (item[1].is_file() and item[1].suffix.lower() == ".pdf")]
                            if len(pdf_items) == 0:
                                has_imgs = any(
                                    wk.is_dir() or (wk.is_file() and wk.suffix.lower() in _IMAGE_EXTS)
                                    for _, wk, _, _ in current_files
                                )
                                hint = (
                                    "（如输入为图片或已执行「PDF 转图片」，请先添加「图片合成 PDF」；如为 Word/Excel 请添加「Office 转 PDF」）"
                                    if has_imgs
                                    else "（如输入为 Word/Excel 请先添加「Office 转 PDF」）"
                                )
                                raise RuntimeError(f"合并步骤未收到任何 PDF 文件{hint}")
                            if len(pdf_items) == 1:
                                bridge.update_terminal("  └─ 仅 1 份 PDF，自动直通进入下一步")
                                bridge.update_progress(1, 1, f"已完成{step_prefix}")
                                continue
                            merge_dir = stage_dir / f"s{step_idx}_m"
                            merge_dir.mkdir(parents=True, exist_ok=True)
                            staged_pdfs = []
                            for m_i, (orig, p, _ex, _meta) in enumerate(pdf_items):
                                item_dir = merge_dir / f"{m_i:03d}"
                                item_dir.mkdir(parents=True, exist_ok=True)
                                # 使用原始文件名作为书签基准，避免前序步骤的 _去边/_可搜索 后缀污染书签
                                clean_pdf_name = f"{orig.stem}.pdf"
                                dst = item_dir / clean_pdf_name
                                shutil.copy2(p, dst)
                                staged_pdfs.append(str(dst))
                            safe_merge_name = core_pdf_merge._validate_output_name(str(opts.get("merge_name") or "流水线合并.pdf"))
                            res = core_pdf_merge.run_pdf_merge(staged_pdfs, safe_merge_name, True, 0)
                            if res.get("status") == "cancelled":
                                return {"status": "cancelled", "msg": "流水线已由用户中止"}
                            if res.get("status") != "success":
                                raise RuntimeError(res.get("msg") or "PDF 合并步骤失败")
                            merged_file = Path(_extract_output_path(res))
                            if non_pdf_items:
                                bridge.update_terminal(
                                    f"  └─ ⚠️ 有 {len(non_pdf_items)} 个非 PDF 文件未参与合并，将原样随同保留输出"
                                )
                            current_files = [(out_parent / safe_merge_name, merged_file, True, None)] + non_pdf_items
                            total_executed_steps += 1
                        elif step_id == "word2pdf":
                            import core_word2pdf
                            office_exts = _STEP_SUPPORTED_EXTS["word2pdf"]
                            office_indices = [
                                i for i, (_, wk, _, _) in enumerate(current_files)
                                if wk.is_file() and wk.suffix.lower() in office_exts
                            ]
                            if not office_indices:
                                bridge.update_terminal("  ├─ 当前队列无 Office 文档，跳过 Office 转 PDF")
                            else:
                                # 若后续启用了「标书脱敏清理」，先对 .docx 预清理修订与批注，防止 Word 转 PDF 时带入审阅痕迹
                                pre_san = "sanitize" in step_list[step_idx:]
                                batch_dir = stage_dir / f"w2p_batch_{step_idx}"
                                batch_dir.mkdir(parents=True, exist_ok=True)
                                staged_map: Dict[int, Path] = {}
                                if pre_san:
                                    import core_tender_check
                                    pre_cfg = {
                                        "clear_metadata": _opt_bool(run_opts, "san_clear_meta", True),
                                        "accept_revisions": _opt_bool(run_opts, "san_accept_rev", True),
                                        "remove_comments": _opt_bool(run_opts, "san_rm_comments", True),
                                        "remove_pdf_annotations": False,
                                    }
                                for bi, ci in enumerate(office_indices):
                                    orig, wk, _, _ = current_files[ci]
                                    staged_src = batch_dir / f"w2p_{bi:04d}{wk.suffix.lower()}"
                                    if pre_san and wk.suffix.lower() == ".docx" and any(pre_cfg.values()):
                                        try:
                                            core_tender_check._sanitize_single_docx(wk, staged_src, pre_cfg)
                                        except Exception as san_exc:
                                            raise RuntimeError(f"{orig.name}: 脱敏预清理失败: {san_exc}") from san_exc
                                    else:
                                        if pre_san and wk.suffix.lower() == ".doc" and _opt_bool(run_opts, "w2p_include_markup", False):
                                            bridge.update_terminal(
                                                f"  ├─ ⚠️ {orig.name} 为旧版 .doc，无法在转 PDF 前纯本地预清理审阅痕迹，请确认是否关闭「保留修订标记」"
                                            )
                                        shutil.copy2(wk, staged_src)
                                    staged_map[ci] = staged_src

                                # 批处理复用同一个 Word/Excel COM 实例（多文件提速 60%~75%）
                                w2p_target = str(next(iter(staged_map.values()))) if len(staged_map) == 1 else str(batch_dir)
                                res = core_word2pdf.run_word2pdf(
                                    w2p_target,
                                    False,
                                    True,
                                    True,
                                    "标题",
                                    False,
                                    include_markup=_opt_bool(run_opts, "w2p_include_markup", False),
                                    excel_fit_width=_opt_bool(run_opts, "w2p_excel_fit_width", True),
                                )
                                if res.get("status") == "cancelled":
                                    return {"status": "cancelled", "msg": "流水线已由用户中止"}
                                if res.get("status") not in ("success", "partial"):
                                    err_msg = str(res.get("msg") or "Office 转 PDF 失败")
                                    for ci, staged_src in staged_map.items():
                                        orig_name = current_files[ci][0].name
                                        err_msg = err_msg.replace(str(staged_src), orig_name).replace(staged_src.name, orig_name)
                                    raise RuntimeError(err_msg)

                                next_files = list(current_files)
                                missing_origs: List[str] = []
                                for ci, staged_src in staged_map.items():
                                    orig, _, ex, pdf_meta = current_files[ci]
                                    out_pdf = staged_src.with_suffix(".pdf")
                                    if not out_pdf.is_file():
                                        tmp_matches = sorted(staged_src.parent.glob(f"{staged_src.stem}__tmp__*.pdf"))
                                        if tmp_matches:
                                            out_pdf = tmp_matches[0]
                                    if out_pdf.is_file():
                                        next_files[ci] = (orig, out_pdf, ex, pdf_meta)
                                    else:
                                        missing_origs.append(orig.name)
                                if missing_origs:
                                    raise RuntimeError(f"Office 转 PDF 失败：{', '.join(missing_origs)}")
                                current_files = next_files
                                total_executed_steps += 1
                        else:
                            next_files = []
                            ran_any = False
                            n_items = max(1, len(current_files))
                            for item_idx, (orig, wk, ex, pdf_meta) in enumerate(current_files):
                                if bridge.is_cancelled():
                                    return {"status": "cancelled", "msg": "流水线已由用户中止"}
                                captured_meta = pdf_meta
                                if (
                                    step_id == "pdf2img"
                                    and "img2pdf" in step_list[step_idx:]
                                    and wk.is_file()
                                    and wk.suffix.lower() == ".pdf"
                                ):
                                    snap = _extract_pdf_structure(wk)
                                    if snap:
                                        captured_meta = snap
                                        toc_n = len(snap.get("toc") or [])
                                        lnk_n = sum(len(v) for v in (snap.get("page_links") or {}).values())
                                        s_parts = []
                                        if toc_n > 0:
                                            s_parts.append(f"书签 {toc_n} 条")
                                        if lnk_n > 0:
                                            s_parts.append(f"页内链接 {lnk_n} 处")
                                        if s_parts:
                                            bridge.update_terminal(
                                                f"  ├─ 已暂存原 PDF 结构（{'、'.join(s_parts)}）待合成后自动还原"
                                            )
                                with bridge.progress_scope(item_idx / n_items, (item_idx + 1) / n_items):
                                    try:
                                        new_wk, did_run = _run_step_on_file(step_id, wk, run_opts)
                                    except RuntimeError as step_err:
                                        err_txt = str(step_err).replace(str(wk), orig.name).replace(wk.name, orig.name)
                                        if orig.name not in err_txt:
                                            err_txt = f"{orig.name}: {err_txt}"
                                        raise RuntimeError(err_txt) from step_err
                                if did_run:
                                    ran_any = True
                                next_files.append((orig, new_wk, ex, captured_meta if did_run else pdf_meta))
                            if not ran_any and step_id not in ("word2pdf", "wordformat"):
                                if any(wk.is_dir() for _, wk, _, _ in current_files):
                                    hint = "（若前序执行了「PDF 转图片」，请勾选「图片合成 PDF」将其合回 PDF）"
                                elif step_id == "rmblank":
                                    hint = "（空白页清理仅适用于 PDF / Word 文档，纯图片输入请取消勾选该步骤）"
                                else:
                                    hint = "（请检查输入类型或在前序添加「Office 转 PDF」/「图片合成 PDF」）"
                                raise RuntimeError(f"步骤「{step_label}」未匹配到任何适用格式的文件{hint}")
                            if ran_any:
                                total_executed_steps += 1
                            current_files = next_files

                        bridge.update_progress(1, 1, f"已完成{step_prefix}")

            if bridge.is_cancelled():
                return {"status": "cancelled", "msg": "流水线已由用户中止"}

            if total_executed_steps == 0:
                return {
                    "status": "error",
                    "msg": "流水线中没有任何步骤对当前输入生效（请检查输入文件格式，或勾选与文件格式匹配的处理步骤）",
                }

            # 发布最终产物（单产物直接保存至同目录，多产物建独立「流水线产出」目录）
            if len(current_files) == 1:
                orig_ref, final_wk, exact_name, _meta = current_files[0]
                published = _publish_pipeline_item(final_wk, out_parent, orig_ref, exact_name, single_mode=True)
                bridge.update_terminal(f"[√] 流水线全部完成 -> {published.name}")
                return {
                    "status": "success",
                    "msg": f"流水线完成（{flow_desc}）-> {published.name}",
                    "data": {"output_path": str(published)},
                }

            out_dir = new_output_directory(out_parent / "流水线产出")
            for orig_ref, final_wk, exact_name, _meta in current_files:
                _publish_pipeline_item(final_wk, out_dir, orig_ref, exact_name, single_mode=False)
            bridge.update_terminal(f"[√] 流水线全部完成，共输出 {len(current_files)} 项产物 -> {out_dir.name}")
            return {
                "status": "success",
                "msg": f"流水线完成（{len(current_files)} 项产物）-> {out_dir.name}",
                "data": {"output_path": str(out_dir)},
            }
    except InterruptedError as ie:
        return {"status": "cancelled", "msg": str(ie)}
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}
