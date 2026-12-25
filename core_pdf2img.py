# -*- coding: utf-8 -*-
import math
import bridge, fitz
from pathlib import Path
from PIL import Image
from safe_output import new_output_directory


def _parse_strict_int(value):
    if isinstance(value, bool) or value is None:
        raise ValueError("not an int")
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if not math.isfinite(value) or not value.is_integer():
            raise ValueError("not a finite integer")
        return int(value)
    s = str(value).strip()
    if not s:
        raise ValueError("empty")
    v = float(s)
    if not math.isfinite(v) or not v.is_integer():
        raise ValueError("not a finite integer")
    return int(v)

def _render_single_pdf_to_imgs(pdf_p: Path, long_edge: int, image_quality: int, report_page_progress: bool = True):
    try:
        with fitz.open(pdf_p) as doc:
            if getattr(doc, "needs_pass", False):
                return {"status": "error", "msg": "PDF 已加密，请先解密后再转图片。"}
            total = len(doc)
            if total == 0:
                return {"status": "error", "msg": "PDF 没有可转换的页面。"}
            out_dir = new_output_directory(pdf_p.parent / f"{pdf_p.stem}_images")
            for index, page in enumerate(doc, 1):
                if bridge.is_cancelled():
                    return {"status": "cancelled", "msg": f"任务已中止（已渲染 {index - 1}/{total} 页）", "data": {"output_path": str(out_dir)}}
                width_pt, height_pt = max(page.rect.width, 1e-6), max(page.rect.height, 1e-6)
                scale = long_edge / max(width_pt, height_pt)
                pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                dpi_x = max(1, round(pix.width * 72 / width_pt))
                dpi_y = max(1, round(pix.height * 72 / height_pt))
                with Image.frombytes("RGB", (pix.width, pix.height), pix.samples) as image:
                    image.save(out_dir / f"{index:04d}.jpg", "JPEG", quality=image_quality, dpi=(dpi_x, dpi_y))
                if report_page_progress and (index % 5 == 0 or index == total):
                    bridge.update_progress(index, total, f"渲染 {pdf_p.name}: {index}/{total} 页")
                if index % 10 == 0:
                    bridge.update_terminal(f"[*] 渲染第 {index}/{total} 页...")
        return {"status": "success", "msg": f"保存至: {out_dir.name}", "data": {"output_path": str(out_dir)}}
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}


@bridge.expose
def run_pdf2img(path, longedge, quality):
    if not path or not str(path).strip():
        return {"status": "error", "msg": "请选择要转为图片的 PDF 文件或文件夹。"}
    try:
        pdf_p = Path(str(path).strip()).resolve()
        try:
            long_edge = _parse_strict_int(longedge)
            image_quality = _parse_strict_int(quality)
        except (TypeError, ValueError, OverflowError):
            return {"status": "error", "msg": "长边像素和质量必须是有效整数。"}
        if long_edge < 1 or long_edge > 20000:
            return {"status": "error", "msg": "图片长边像素必须在 1 ~ 20000 之间。"}
        if not (1 <= image_quality <= 100):
            return {"status": "error", "msg": "JPG 质量必须在 1 ~ 100 之间。"}

        if pdf_p.is_dir():
            pdfs = sorted(
                [p for p in pdf_p.iterdir() if p.is_file() and p.suffix.lower() == ".pdf" and not p.name.startswith("~$")],
                key=lambda x: x.name.lower(),
            )
            if not pdfs:
                return {"status": "error", "msg": "文件夹中未找到可转换的 PDF 文件。"}
            succeeded = 0
            failed = []
            for idx, item in enumerate(pdfs, 1):
                if bridge.is_cancelled():
                    return {"status": "cancelled", "msg": f"任务已中止（已完成 {succeeded}/{len(pdfs)} 个）", "data": {"output_path": str(pdf_p)}}
                bridge.update_progress(idx - 1, len(pdfs), f"批量转图片 ({idx}/{len(pdfs)}): {item.name}")
                bridge.update_terminal(f"[*] 批量转图片 ({idx}/{len(pdfs)}): {item.name}")
                res = _render_single_pdf_to_imgs(item, long_edge, image_quality, report_page_progress=False)
                if res.get("status") == "success":
                    succeeded += 1
                elif res.get("status") == "cancelled":
                    return {"status": "cancelled", "msg": f"任务已中止（已完成 {succeeded}/{len(pdfs)} 个）", "data": {"output_path": str(pdf_p)}}
                else:
                    failed.append(f"{item.name}: {res.get('msg', '失败')}")
                bridge.update_progress(idx, len(pdfs), f"批量转图片已完成 {idx}/{len(pdfs)}")
            if succeeded == 0:
                return {"status": "error", "msg": f"全部转换失败：{failed[0] if failed else '未知错误'}"}
            if failed:
                return {"status": "partial", "msg": f"批量转图部分完成：成功 {succeeded}/{len(pdfs)} 个，失败 {len(failed)} 个", "data": {"output_path": str(pdf_p)}}
            return {"status": "success", "msg": f"批量转图完成：共处理 {succeeded} 个 PDF", "data": {"output_path": str(pdf_p)}}

        if not pdf_p.is_file():
            return {"status": "error", "msg": "选中的 PDF 文件不存在或无效。"}

        return _render_single_pdf_to_imgs(pdf_p, long_edge, image_quality)
    except Exception as e:
        return {"status": "error", "msg": str(e)}
