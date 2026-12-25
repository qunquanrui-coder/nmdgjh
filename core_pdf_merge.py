# -*- coding: utf-8 -*-

import math
import re
import tempfile
from pathlib import Path, PureWindowsPath
from typing import Any, Dict, List, Sequence, Union

import fitz

import bridge
from safe_output import publish_output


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
) -> Dict[str, Any]:
    """合并多个 PDF 或文件夹内全部 PDF，自动生成/保留书签，支持统一旋转与安全防覆盖输出。"""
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

                    start_page_1based = total_pages + 1
                    merged_doc.insert_pdf(src_doc)
                    merged_file_count += 1

                    if rot != 0:
                        for p_i in range(total_pages, total_pages + page_cnt):
                            page = merged_doc[p_i]
                            page.set_rotation((int(page.rotation or 0) + rot) % 360)

                    if add_bookmarks:
                        merged_toc.append([1, pdf_path.stem, start_page_1based])
                        prev_lvl = 1
                        try:
                            src_toc = src_doc.get_toc(simple=True) or []
                            for lvl, title, pno in src_toc:
                                if isinstance(pno, int) and 1 <= pno <= page_cnt:
                                    raw_lvl = max(2, int(lvl) + 1)
                                    # 保证层级增量不超过 +1，防止 PyMuPDF set_toc 抛 ValueError 丢失全部书签
                                    clamped_lvl = min(9, prev_lvl + 1, raw_lvl)
                                    merged_toc.append([clamped_lvl, str(title), total_pages + pno])
                                    prev_lvl = clamped_lvl
                        except Exception:
                            pass

                    total_pages += page_cnt

            if total_pages == 0:
                return {"status": "error", "msg": "所有输入 PDF 均为空文档，未能生成合并结果"}

            if add_bookmarks and merged_toc:
                try:
                    merged_doc.set_toc(merged_toc)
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
