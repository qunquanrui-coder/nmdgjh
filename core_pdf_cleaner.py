# -*- coding: utf-8 -*-
import bridge
import fitz  # PyMuPDF
import cv2
import numpy as np
from pathlib import Path
import time
import tempfile
from safe_output import publish_output

@bridge.expose
def run_pdf_cleaner(path_str: str):
    """PDF 扫描件智能去黑边核心逻辑 (接入 bridge 终端版)"""
    try:
        if not (path_str or "").strip():
            return {"status": "error", "msg": "请选择要去黑边的 PDF 文件或文件夹"}
        target_path = Path(path_str.strip()).resolve()
        pdf_files = []

        if target_path.is_file() and target_path.suffix.lower() == '.pdf':
            pdf_files = [target_path]
            output_dir = target_path.parent
        elif target_path.is_dir():
            pdf_files = sorted(
                (p for p in target_path.glob("*.pdf") if p.is_file() and not p.name.startswith("~$")),
                key=lambda x: x.name.lower(),
            )
            output_dir = target_path / "已去边"
            if pdf_files and not output_dir.exists():
                output_dir.mkdir()
        else:
            return {"status": "error", "msg": "无效的路径，请选择 PDF 文件或包含 PDF 的文件夹"}

        if not pdf_files:
            return {"status": "error", "msg": "未找到任何 PDF 文件！"}

        bridge.update_terminal(f"[*] 共找到 {len(pdf_files)} 个 PDF 文件，准备处理...")

        success_count = 0
        failed_files = []
        last_output_path = None
        for idx, pdf_path in enumerate(pdf_files):
            if bridge.is_cancelled():
                return {
                    "status": "cancelled",
                    "msg": f"任务已中止（已完成 {success_count}/{len(pdf_files)} 个）",
                    "data": {"output_path": str(output_dir)},
                }
            bridge.update_progress(idx, len(pdf_files), f"去黑边 {pdf_path.name} ({idx + 1}/{len(pdf_files)})")
            bridge.update_terminal(f"[*] 正在处理 ({idx + 1}/{len(pdf_files)}): {pdf_path.name}")

            if target_path.is_file():
                out_name = f"{pdf_path.stem}_去边{pdf_path.suffix}"
                out_path = output_dir / out_name
            else:
                out_path = output_dir / pdf_path.name

            doc = None
            try:
                doc = fitz.open(str(pdf_path))
                if getattr(doc, "needs_pass", False):
                    raise ValueError("PDF 已加密，请先解密后再去黑边")
                total_pages = len(doc)

                for page_num in range(total_pages):
                    if bridge.is_cancelled():
                        return {
                            "status": "cancelled",
                            "msg": f"任务已中止（已完成 {success_count}/{len(pdf_files)} 个）",
                            "data": {"output_path": str(output_dir)},
                        }
                    if page_num % 10 == 0 or page_num == total_pages - 1:
                        if len(pdf_files) == 1:
                            bridge.update_progress(page_num + 1, total_pages, f"去黑边 {pdf_path.name}: {page_num + 1}/{total_pages} 页")
                        if page_num % 10 == 0:
                            bridge.update_terminal(f"  └─ 正在扫描页面 {page_num + 1}/{total_pages}...")
                            time.sleep(0.01)

                    page = doc[page_num]
                    page.set_cropbox(page.mediabox)

                    # 直接以灰度无透明通道渲染，避免 RGBA/CMYK/Gray+Alpha 触发 OpenCV 通道数断言崩溃并减少 3 倍内存占用
                    pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), colorspace=fitz.csGRAY, alpha=False)
                    gray = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.h, pix.w)

                    thresh = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, 51, 15)
                    contours, _ = cv2.findContours(thresh, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

                    h_img, w_img = thresh.shape
                    edge_dist_x = int(w_img * 0.03)
                    edge_dist_y = int(h_img * 0.03)

                    valid_x, valid_y = [], []

                    for cnt in contours:
                        x, y, w, h = cv2.boundingRect(cnt)
                        if w * h < 15:
                            continue
                        if (x <= edge_dist_x or (x + w) >= (w_img - edge_dist_x) or
                            y <= edge_dist_y or (y + h) >= (h_img - edge_dist_y)):
                            continue
                        valid_x.extend([x, x + w])
                        valid_y.extend([y, y + h])

                    if valid_x and valid_y:
                        min_x, max_x = min(valid_x), max(valid_x)
                        min_y, max_y = min(valid_y), max(valid_y)

                        scale = 2.0
                        rx0, ry0, rx1, ry1 = page.rect
                        pdf_min_x = max(rx0, rx0 + min_x / scale - 5)
                        pdf_max_x = min(rx1, rx0 + max_x / scale + 5)
                        pdf_min_y = max(ry0, ry0 + min_y / scale - 5)
                        pdf_max_y = min(ry1, ry0 + max_y / scale + 5)

                        r_top = fitz.Rect(rx0, ry0, rx1, pdf_min_y)
                        r_bottom = fitz.Rect(rx0, pdf_max_y, rx1, ry1)
                        r_left = fitz.Rect(rx0, pdf_min_y, pdf_min_x, pdf_max_y)
                        r_right = fitz.Rect(pdf_max_x, pdf_min_y, rx1, pdf_max_y)

                        try:
                            page.wrap_contents()
                        except Exception:
                            pass
                        derot = page.derotation_matrix
                        for r in [r_top, r_bottom, r_left, r_right]:
                            if r.width > 0 and r.height > 0:
                                draw_r = (r * derot).normalize()
                                if draw_r.width > 0 and draw_r.height > 0:
                                    page.draw_rect(draw_r, color=None, fill=(1, 1, 1))
                    else:
                        # A surrounding border can hide all interior contours.
                        # Never obscure a page when content bounds are uncertain.
                        bridge.update_terminal(f"  └─ ⚠️ 第 {page_num + 1} 页无法确定内容边界，保留原页面")

                # Save first, then publish under a unique name so earlier results
                # survive both successful reruns and failed writes.
                with tempfile.TemporaryDirectory(dir=str(output_dir)) as tmpdir:
                    temporary_pdf = Path(tmpdir) / "result.pdf"
                    doc.save(str(temporary_pdf))
                    out_path = publish_output(temporary_pdf, out_path)

                success_count += 1
                last_output_path = out_path
                bridge.update_terminal(f"  └─ ✅ 保存成功: {out_path.name}")
            except Exception as file_err:
                failed_files.append(f"{pdf_path.name}: {file_err}")
                bridge.update_terminal(f"  └─ [x] 处理失败: {pdf_path.name} - {file_err}")
                if target_path.is_file():
                    return {"status": "error", "msg": str(file_err)}
            finally:
                if doc is not None:
                    doc.close()

        if success_count == 0:
            return {"status": "error", "msg": f"全部文件去边失败：{failed_files[0] if failed_files else '未知错误'}"}

        output_ref = str(last_output_path if target_path.is_file() else output_dir)
        if failed_files:
            return {
                "status": "partial",
                "msg": f"部分完成：成功去边 {success_count}/{len(pdf_files)} 个，失败 {len(failed_files)} 个。",
                "data": {"output_path": output_ref},
            }

        return {
            "status": "success",
            "msg": f"执行完毕！成功去边 {success_count}/{len(pdf_files)} 个文件。",
            "data": {"output_path": output_ref},
        }
    except Exception as e:
        import traceback
        traceback.print_exc()
        return {"status": "error", "msg": str(e)}
