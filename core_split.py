# -*- coding: utf-8 -*-
import bridge, os, re, mmap, tempfile, fitz
from pathlib import Path
from safe_output import new_output_directory
try: import pypdf
except Exception: pypdf = None
try: import pikepdf
except Exception: pikepdf = None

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

def _split_single_pdf(pdf_path: Path, mode, fixed, parts, start, end, report_page_progress: bool = True):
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

        # 还原：平均/定长/提取 算法逻辑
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
        else:
            return {"status": "error", "msg": f"未知拆分模式: {mode}"}

        out_dir = new_output_directory(pdf_path.parent / f"{base_n}_{mode}")
        for idx, (s, e) in enumerate(ranges, 1):
            if bridge.is_cancelled():
                return {"status": "cancelled", "msg": f"任务已中止（已导出 {idx - 1}/{len(ranges)} 份）", "data": {"output_path": str(out_dir)}}
            fname = f"{base_n}_Part{idx}_P{s}-{e}.pdf"
            with fitz.open() as new_doc:
                new_doc.insert_pdf(doc, from_page=s - 1, to_page=e - 1)
                new_doc.save(str(out_dir / fname))
            bridge.update_terminal(f"[*] 导出: {fname}")
            if report_page_progress:
                bridge.update_progress(idx, len(ranges), f"拆分 {pdf_path.name} ({idx}/{len(ranges)})")
        return {"status": "success", "msg": f"保存至: {out_dir.name}", "data": {"output_path": str(out_dir)}}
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
def run_split(path, mode, fixed, parts, start, end):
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
                    res = _split_single_pdf(pdf, mode, fixed, parts, start, end, report_page_progress=False)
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
        return _split_single_pdf(target, mode, fixed, parts, start, end, report_page_progress=True)
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}
