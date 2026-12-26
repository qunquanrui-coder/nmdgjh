# -*- coding: utf-8 -*-
import bridge, math, os, re, mmap, tempfile, fitz
from pathlib import Path
from safe_output import new_output_directory
try: import pypdf
except Exception: pypdf = None
try: import pikepdf
except Exception: pikepdf = None

_SAFE_SPLIT_URI_RE = re.compile(
    r"^(?:(?:https?|ftp)://[^\s\x00-\x1f\x7f]|(?:mailto|tel):[^\s\x00-\x1f\x7f])[^\x00-\x1f\x7f]*$",
    re.IGNORECASE,
)


def _slice_toc_for_range(src_toc, start_1based: int, end_1based: int):
    """
    提取与 [start_1based, end_1based] 相关的目录书签并重映射页码与层级：
    - 使用祖先层级栈保持同级兄弟书签平级，彻底避免切片后兄弟变父子的阶梯退化；
    - 保留子树与该分卷重叠的 LINK_NONE 分组容器与合法 LINK_URI 外链书签；
    - 仅在 LINK_GOTO 时复制页面坐标 `to`。
    """
    if not src_toc:
        return []

    parsed = []
    for item in src_toc:
        if not isinstance(item, (list, tuple)) or len(item) < 3:
            continue
        raw_l, raw_p = item[0], item[2]
        if isinstance(raw_l, bool) or isinstance(raw_p, bool):
            continue
        try:
            lvl_i = max(1, int(raw_l or 1))
            pno = int(raw_p)
        except (TypeError, ValueError):
            continue
        dest = item[3] if len(item) >= 4 and isinstance(item[3], dict) else {}
        parsed.append((lvl_i, str(item[1] or ""), pno, dest))

    if not parsed:
        return []

    # 判定每个条目是否直接命中区间，或其子树包含命中区间的后代（用于保留分组容器 LINK_NONE 与外链）
    keep = [False] * len(parsed)
    for i, (_lvl, _title, pno, dest) in enumerate(parsed):
        kind = dest.get("kind", fitz.LINK_GOTO if pno >= 1 else fitz.LINK_NONE)
        if kind in (fitz.LINK_GOTO, fitz.LINK_NAMED) and start_1based <= pno <= end_1based:
            keep[i] = True
            # 回溯标记其祖先中的 LINK_NONE 分组容器
            cur_lvl = _lvl
            for anc in range(i - 1, -1, -1):
                if parsed[anc][0] < cur_lvl:
                    cur_lvl = parsed[anc][0]
                    anc_dest = parsed[anc][3]
                    anc_kind = anc_dest.get("kind", fitz.LINK_GOTO if parsed[anc][2] >= 1 else fitz.LINK_NONE)
                    if anc_kind == fitz.LINK_NONE:
                        keep[anc] = True
                    if cur_lvl == 1:
                        break
        elif kind == fitz.LINK_URI and isinstance(dest.get("uri"), str) and _SAFE_SPLIT_URI_RE.match(dest["uri"].strip()):
            # 若该外链紧邻/位于区间内上下文，仅在前后存在命中书签或整卷起止包含第 1 页时保留
            if start_1based == 1:
                keep[i] = True

    out = []
    orig_stack = []
    for i, (lvl_i, title, pno, dest) in enumerate(parsed):
        if not keep[i]:
            continue
        while orig_stack and orig_stack[-1] >= lvl_i:
            orig_stack.pop()
        orig_stack.append(lvl_i)
        remapped_lvl = min(9, len(orig_stack))

        default_kind = fitz.LINK_GOTO if pno >= 1 else fitz.LINK_NONE
        kind = dest.get("kind", default_kind)
        new_dest = {}
        if kind == fitz.LINK_URI and isinstance(dest.get("uri"), str) and _SAFE_SPLIT_URI_RE.match(dest["uri"].strip()):
            new_dest["kind"] = fitz.LINK_URI
            new_dest["uri"] = dest["uri"].strip()
            out_p = -1
        elif kind in (fitz.LINK_GOTO, fitz.LINK_NAMED) and start_1based <= pno <= end_1based:
            new_p = pno - start_1based + 1
            new_dest["kind"] = fitz.LINK_GOTO
            new_dest["page"] = new_p - 1
            if kind == fitz.LINK_GOTO:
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
        else:
            new_dest["kind"] = fitz.LINK_NONE
            out_p = -1

        for sk in ("bold", "italic", "color"):
            if sk in dest and dest[sk] is not None:
                new_dest[sk] = dest[sk]
        out.append([remapped_lvl, title, out_p, new_dest])
    return out


def _measure_range_bytes(doc, start_1based: int, end_1based: int, src_toc=None) -> int:
    with fitz.open() as tmp_doc:
        tmp_doc.insert_pdf(doc, from_page=start_1based - 1, to_page=end_1based - 1)
        if src_toc:
            part_toc = _slice_toc_for_range(src_toc, start_1based, end_1based)
            if part_toc:
                try:
                    tmp_doc.set_toc(part_toc, collapse=0)
                except Exception:
                    pass
        try:
            return len(tmp_doc.tobytes(garbage=3, deflate=True))
        except Exception:
            return len(tmp_doc.tobytes(deflate=True))


def _compute_size_ranges(doc, total: int, max_mb: float, src_toc=None, report_progress: bool = False):
    """按单卷 MB 上限自动划分页码区间（带测算缓存、上一卷页跨度热启动与进度推送，避免 O(V*N) 重复序列化）。"""
    limit_bytes = int(max_mb * 1024 * 1024)
    ranges = []
    cache = {}

    def _measure(s: int, e: int) -> int:
        key = (s, e)
        if key not in cache:
            cache[key] = _measure_range_bytes(doc, s, e, src_toc=src_toc)
        return cache[key]

    cur = 1
    prev_span = 1
    while cur <= total:
        if bridge.is_cancelled():
            return None
        if report_progress:
            bridge.update_progress(cur - 1, total, f"测算分卷边界（第 {cur}/{total} 页）")

        single_sz = _measure(cur, cur)
        if single_sz > limit_bytes:
            bridge.update_terminal(
                f"  ⚠️ 第 {cur} 页单页体积约 {single_sz / (1024 * 1024):.2f}MB，已超过上限 {max_mb:g}MB，单独成卷"
            )
            ranges.append((cur, cur))
            cur += 1
            prev_span = 1
            continue

        if cur == total:
            ranges.append((cur, total))
            break

        # 以 prev_span 热启动指数探测，避免每轮无条件序列化全部剩余页面
        lo = cur
        step = max(1, prev_span)
        hi = min(total, cur + step)
        while hi < total and _measure(cur, hi) <= limit_bytes:
            if bridge.is_cancelled():
                return None
            lo = hi
            step *= 2
            hi = min(total, cur + step)

        if _measure(cur, hi) <= limit_bytes:
            lo = hi
        else:
            left, right = lo, hi - 1
            while left < right:
                if bridge.is_cancelled():
                    return None
                mid = (left + right + 1) // 2
                if _measure(cur, mid) <= limit_bytes:
                    left = mid
                else:
                    right = mid - 1
            lo = left

        ranges.append((cur, lo))
        prev_span = max(1, lo - cur + 1)
        cur = lo + 1
    return ranges

def _open_pdf_robust(path):
    # ✨ 严格还原五级强攻打开策略
    errs = []
    try: return fitz.open(path), None
    except Exception as e: errs.append(f"Direct: {e}")
    f = None
    mm = None
    mv = None
    try:
        f = open(path, "rb")
        mm = mmap.mmap(f.fileno(), 0, access=mmap.ACCESS_READ)
        mv = memoryview(mm)
        doc = fitz.open(stream=mv, filetype="pdf")
        doc._mmap_mv = mv; doc._mmap_ref = mm; doc._mmap_file = f
        return doc, None
    except Exception as e:
        errs.append(f"Mmap: {e}")
        if mv is not None:
            try: mv.release()
            except Exception: pass
        if mm is not None:
            try: mm.close()
            except Exception: pass
        if f is not None:
            try: f.close()
            except Exception: pass
    if pypdf:
        tmp = None
        try:
            reader = pypdf.PdfReader(path, strict=False); writer = pypdf.PdfWriter()
            for p in reader.pages: writer.add_page(p)
            fd, tmp = tempfile.mkstemp(prefix=".split_pypdf_", suffix=".pdf")
            os.close(fd)
            with open(tmp, "wb") as tf: writer.write(tf)
            doc = fitz.open(tmp); doc._tmp_path = tmp
            return doc, None
        except Exception as e:
            errs.append(f"PyPDF_Rewrite: {e}")
            if tmp and os.path.exists(tmp):
                try: os.remove(tmp)
                except Exception: pass
    if pikepdf:
        tmp = None
        try:
            fd, tmp = tempfile.mkstemp(prefix=".split_pikepdf_", suffix=".pdf")
            os.close(fd)
            with pikepdf.open(path, allow_overwriting_input=True) as pdf: pdf.save(tmp)
            doc = fitz.open(tmp); doc._tmp_path = tmp
            return doc, None
        except Exception as e:
            errs.append(f"PikePDF_Rewrite: {e}")
            if tmp and os.path.exists(tmp):
                try: os.remove(tmp)
                except Exception: pass
    return None, " | ".join(errs)

def _split_single_pdf(pdf_path: Path, mode, fixed, parts, start, end, report_page_progress: bool = True, max_mb=None):
    doc, err = _open_pdf_robust(str(pdf_path))
    if doc is None:
        return {"status": "error", "msg": err}
    try:
        if getattr(doc, "needs_pass", False):
            return {"status": "error", "msg": "PDF 已加密，请先使用「PDF 权限解密」工具解密后再拆分。"}
        base_n = re.sub(r'[\\/:*?"<>|]', '_', pdf_path.stem)
        total = len(doc)
        if total == 0:
            return {"status": "error", "msg": "PDF 没有可拆分的页面。"}

        try:
            src_toc = doc.get_toc(simple=False) or []
        except Exception:
            src_toc = []

        # 还原：平均/定长/提取 + 新增按体积上限(MB)自动分卷
        ranges = []
        if mode == "split_avg":
            try:
                p_val = int(parts)
            except (TypeError, ValueError):
                return {"status": "error", "msg": "拆分数必须是大于 0 的整数。"}
            if p_val < 1:
                return {"status": "error", "msg": "拆分数必须大于 0。"}
            p = min(p_val, total)
            b, r = total // p, total % p
            cur = 1
            for i in range(p):
                sz = b + (1 if i < r else 0)
                ranges.append((cur, cur + sz - 1))
                cur += sz
        elif mode == "split_fixed":
            try:
                step = int(fixed)
            except (TypeError, ValueError):
                return {"status": "error", "msg": "每份页数必须是大于 0 的整数。"}
            if step < 1:
                return {"status": "error", "msg": "每份页数必须大于 0。"}
            for i in range(1, total + 1, step):
                ranges.append((i, min(i + step - 1, total)))
        elif mode == "extract":
            try:
                raw_s, raw_e = int(start), int(end)
            except (TypeError, ValueError):
                return {"status": "error", "msg": "起始页和结束页必须是有效整数。"}
            if raw_s < 1 or raw_e < 1:
                return {"status": "error", "msg": "页码必须从 1 开始。"}
            if raw_s > total:
                return {"status": "error", "msg": f"起始页 {raw_s} 超出文档总页数 ({total} 页)。"}
            s, e = raw_s, min(raw_e, total)
            if s > e:
                return {"status": "error", "msg": "提取范围无效：起始页不能大于结束页"}
            ranges = [(s, e)]
        elif mode == "split_size":
            if isinstance(max_mb, bool):
                return {"status": "error", "msg": "每卷体积上限(MB)必须是有效数字。"}
            try:
                mb_val = float(max_mb)
            except (TypeError, ValueError, OverflowError):
                return {"status": "error", "msg": "每卷体积上限(MB)必须是有效数字。"}
            if not math.isfinite(mb_val) or not (0.2 <= mb_val <= 2048.0):
                return {"status": "error", "msg": "每卷体积上限必须在 0.2 ~ 2048 MB 之间。"}
            bridge.update_terminal(f"[*] 正在按单卷 ≤ {mb_val:g}MB 智能测算分卷边界...")
            ranges = _compute_size_ranges(doc, total, mb_val, src_toc=src_toc, report_progress=report_page_progress)
            if ranges is None:
                return {"status": "cancelled", "msg": "任务已中止"}
        else:
            return {"status": "error", "msg": f"未知拆分模式: {mode}"}

        out_dir = new_output_directory(pdf_path.parent / f"{base_n}_{mode}")
        for idx, (s, e) in enumerate(ranges, 1):
            if bridge.is_cancelled():
                return {"status": "cancelled", "msg": f"任务已中止（已导出 {idx - 1}/{len(ranges)} 份）", "data": {"output_path": str(out_dir)}}
            fname = f"{base_n}_Part{idx}_P{s}-{e}.pdf"
            out_file = out_dir / fname
            with fitz.open() as new_doc:
                new_doc.insert_pdf(doc, from_page=s - 1, to_page=e - 1)
                part_toc = _slice_toc_for_range(src_toc, s, e)
                if part_toc:
                    try:
                        new_doc.set_toc(part_toc, collapse=0)
                    except Exception:
                        try:
                            new_doc.set_toc([[row[0], row[1], row[2]] for row in part_toc], collapse=0)
                        except Exception:
                            pass
                try:
                    new_doc.save(str(out_file), garbage=3, deflate=True)
                except Exception:
                    new_doc.save(str(out_file))
            size_mb = out_file.stat().st_size / (1024 * 1024) if out_file.exists() else 0.0
            bridge.update_terminal(f"[*] 导出: {fname}（{size_mb:.2f}MB）")
            if report_page_progress:
                bridge.update_progress(idx, len(ranges), f"拆分 {pdf_path.name} ({idx}/{len(ranges)})")
        return {"status": "success", "msg": f"共拆分 {len(ranges)} 份，保存至: {out_dir.name}", "data": {"output_path": str(out_dir)}}
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}
    finally:
        doc.close()
        if hasattr(doc, "_mmap_mv") and doc._mmap_mv is not None:
            try: doc._mmap_mv.release()
            except Exception: pass
        if hasattr(doc, "_mmap_ref") and doc._mmap_ref is not None:
            try: doc._mmap_ref.close()
            except Exception: pass
        if hasattr(doc, "_mmap_file") and doc._mmap_file is not None:
            try: doc._mmap_file.close()
            except Exception: pass
        if hasattr(doc, "_tmp_path") and os.path.exists(doc._tmp_path):
            try: os.remove(doc._tmp_path)
            except Exception: pass


@bridge.expose
def run_split(path, mode, fixed, parts, start, end, max_mb=None):
    try:
        if not path or not str(path).strip():
            return {"status": "error", "msg": "请选择要拆分的 PDF 文件或文件夹。"}
        target = Path(str(path).strip())
        if target.is_dir():
            pdfs = sorted(
                [p for p in target.iterdir() if p.is_file() and p.suffix.lower() == ".pdf" and not p.name.startswith("~$")],
                key=lambda x: x.name.lower(),
            )
            if not pdfs:
                return {"status": "error", "msg": "文件夹中未找到可拆分的 PDF 文件。"}
            succeeded = 0
            failed = []
            for idx, pdf in enumerate(pdfs, 1):
                if bridge.is_cancelled():
                    return {"status": "cancelled", "msg": f"任务已中止（已完成 {succeeded}/{len(pdfs)} 个）", "data": {"output_path": str(target)}}
                bridge.update_progress(idx - 1, len(pdfs), f"批量拆分 ({idx}/{len(pdfs)}): {pdf.name}")
                bridge.update_terminal(f"[*] 批量拆分 ({idx}/{len(pdfs)}): {pdf.name}")
                try:
                    res = _split_single_pdf(pdf, mode, fixed, parts, start, end, report_page_progress=False, max_mb=max_mb)
                except Exception as file_err:
                    res = {"status": "error", "msg": str(file_err)}
                if res.get("status") == "success":
                    succeeded += 1
                elif res.get("status") == "cancelled":
                    return {"status": "cancelled", "msg": f"任务已中止（已完成 {succeeded}/{len(pdfs)} 个）", "data": {"output_path": str(target)}}
                else:
                    failed.append(f"{pdf.name}: {res.get('msg', '失败')}")
                bridge.update_progress(idx, len(pdfs), f"批量拆分已完成 {idx}/{len(pdfs)}")
            if succeeded == 0:
                return {"status": "error", "msg": f"全部拆分失败：{failed[0] if failed else '未知错误'}"}
            if failed:
                return {"status": "partial", "msg": f"批量拆分部分完成：成功 {succeeded}/{len(pdfs)} 个，失败 {len(failed)} 个", "data": {"output_path": str(target)}}
            return {"status": "success", "msg": f"批量拆分完成：共处理 {succeeded} 个 PDF", "data": {"output_path": str(target)}}

        if not target.is_file():
            return {"status": "error", "msg": "选中的 PDF 文件不存在或不是有效文件。"}
        return _split_single_pdf(target, mode, fixed, parts, start, end, report_page_progress=True, max_mb=max_mb)
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}
