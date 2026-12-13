import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

import fitz
import numpy as np
from docx import Document
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart
from PIL import Image, ImageDraw, ImageFilter

import bridge
import build_modern
import core_blank_page
import core_diff
import core_img2pdf
import core_invoice
import core_ocr
import core_pdf_cleaner
import core_pdf_replace
import core_unlock
import core_word2pdf


class CrossValidationBugfixTests(unittest.TestCase):
    def test_rapidocr_blurry_chinese_pdf_creates_searchable_text_layer(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # 构造高分辨率模糊中文扫描页
            img = Image.new("RGB", (900, 320), (242, 240, 236))
            draw = ImageDraw.Draw(img)
            try:
                from PIL import ImageFont
                font = ImageFont.truetype("C:/Windows/Fonts/msyh.ttc", 38)
            except Exception:
                font = None
            draw.text((50, 90), "泉泉百宝箱 2026 OCR", fill=(95, 95, 95), font=font)
            blurry = img.filter(ImageFilter.GaussianBlur(radius=1.5))
            buf = io.BytesIO()
            blurry.save(buf, format="JPEG", quality=55)

            pdf_path = root / "blurry_scan.pdf"
            with fitz.open() as doc:
                p = doc.new_page(width=600, height=220)
                p.insert_image(p.rect, stream=buf.getvalue())
                doc.save(pdf_path)

            res = core_ocr.run_ocr(str(pdf_path), engine="rapidocr", enhance_mode="auto", dpi=200, skip_existing_text=False)
            self.assertEqual(res["status"], "success", res)
            out_path = Path(res["data"]["output_path"])
            self.assertTrue(out_path.is_file())
            with fitz.open(out_path) as out_doc:
                extracted = out_doc[0].get_text("text")
            self.assertIn("2026", extracted)

    def test_rapidocr_rotated_and_vertical_text_lands_inside_visual_box(self):
        for rot in (0, 90, 180, 270):
            with fitz.open() as doc:
                page = doc.new_page(width=400, height=600)
                page.set_rotation(rot)
                rect = page.rect
                img_w, img_h = int(rect.width * 2), int(rect.height * 2)
                # 横排框：视觉坐标 (40, 80, 200, 110) -> 像素 (80, 160, 400, 220)
                h_box = [[80, 160], [400, 160], [400, 220], [80, 220]]
                # 竖排框：视觉坐标 (260, 60, 290, 260) -> 像素 (520, 120, 580, 520)
                v_box = [[520, 120], [580, 120], [580, 520], [520, 520]]
                items = [
                    [h_box, "测试横排ABC", 0.98],
                    [v_box, "竖排文字测试", 0.96],
                ]
                inserted = core_ocr._insert_invisible_text_layer(page, items, (img_w, img_h))
                self.assertEqual(inserted, 2)
                raw = doc.tobytes()

            with fitz.open(stream=raw, filetype="pdf") as check_doc:
                cp = check_doc[0]
                blocks = cp.get_text("blocks")
                self.assertEqual(len(blocks), 2, f"rot={rot} blocks={blocks}")
                h_blk = [b for b in blocks if "测试横排ABC" in b[4]][0]
                v_blk = [b for b in blocks if "竖排文字测试" in b[4]][0]
                # PyMuPDF get_text("blocks") 返回未旋转坐标，乘 rotation_matrix 转为视觉坐标核验
                rmat = cp.rotation_matrix
                h_vis = (fitz.Rect(h_blk[:4]) * rmat).normalize()
                v_vis = (fitz.Rect(v_blk[:4]) * rmat).normalize()
                # 横排应落在 (40..200, 80..110) 附近
                self.assertGreaterEqual(h_vis.x0, 30, f"rot={rot} h_vis={h_vis}")
                self.assertLessEqual(h_vis.x1, 220, f"rot={rot} h_vis={h_vis}")
                self.assertGreaterEqual(h_vis.y0, 65, f"rot={rot} h_vis={h_vis}")
                self.assertLessEqual(h_vis.y1, 125, f"rot={rot} h_vis={h_vis}")
                # 竖排应落在 (250..305, 50..275) 附近
                self.assertGreaterEqual(v_vis.x0, 250, f"rot={rot} v_vis={v_vis}")
                self.assertLessEqual(v_vis.x1, 305, f"rot={rot} v_vis={v_vis}")
                self.assertGreaterEqual(v_vis.y0, 50, f"rot={rot} v_vis={v_vis}")
                self.assertLessEqual(v_vis.y1, 275, f"rot={rot} v_vis={v_vis}")

    def test_rapidocr_auto_mode_skips_enhancement_on_blank_page(self):
        white = np.full((300, 300, 3), 255, dtype=np.uint8)
        calls = []

        def fake_engine(img):
            calls.append(img.shape)
            return [], None

        items, _, used_enh = core_ocr._recognize_page_with_enhancement(fake_engine, white, enhance_mode="auto")
        self.assertEqual(items, [])
        self.assertFalse(used_enh)
        self.assertEqual(len(calls), 1, "Blank page should only run a single pass without blur enhancement")

    def test_ocr_collect_skips_tmp_and_validates_params(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            (folder / "doc.pdf").write_bytes(b"%PDF")
            (folder / "doc_可搜索__tmp__1234abcd.pdf").write_bytes(b"%PDF")
            collected = core_ocr._collect_pdf_files(folder)
            self.assertEqual([p.name for p in collected], ["doc.pdf"])

            self.assertEqual(core_ocr.run_ocr(str(folder), engine="invalid")["status"], "error")
            self.assertEqual(core_ocr.run_ocr(str(folder), enhance_mode="invalid")["status"], "error")
            self.assertEqual(core_ocr.run_ocr(str(folder), dpi=50)["status"], "error")
            self.assertEqual(core_ocr.run_ocr(str(folder), dpi="nan")["status"], "error")

    def test_pdf_cleaner_preserves_content_on_rotated_page(self):
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "rot90.pdf"
            with fitz.open() as doc:
                page = doc.new_page(width=400, height=600)
                page.set_rotation(90)
                # 在视觉坐标系 (600x400) 中间画深色块，在左边缘画黑边
                derot = page.derotation_matrix
                page.draw_rect((fitz.Rect(0, 0, 10, 400) * derot).normalize(), color=None, fill=(0, 0, 0))
                page.draw_rect((fitz.Rect(220, 150, 380, 250) * derot).normalize(), color=None, fill=(0, 0, 0))
                doc.save(source)

            res = core_pdf_cleaner.run_pdf_cleaner(str(source))
            self.assertEqual(res["status"], "success", res)
            out_pdf = Path(res["data"]["output_path"])
            with fitz.open(out_pdf) as out_doc:
                pix = out_doc[0].get_pixmap(matrix=fitz.Matrix(1, 1), colorspace=fitz.csGRAY, alpha=False)
                arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.h, pix.w)
                # 视觉中央 (x=300, y=200) 必须仍为黑色正文，不能被误涂白！
                self.assertLess(int(arr[200, 300]), 50, "Center content on 90-deg rotated page was erased!")
                # 视觉左黑边 (x=4, y=200) 应被涂白
                self.assertGreater(int(arr[200, 4]), 240, "Left black border on 90-deg rotated page was not cleaned!")

    def test_invoice_tax_rate_13_percent_not_shadowed_by_3_percent(self):
        self.assertEqual(core_invoice.get_standard_rate("113%"), 0.13)
        self.assertEqual(core_invoice.get_standard_rate("213%"), 0.13)
        self.assertEqual(core_invoice.get_standard_rate("3%"), 0.03)
        self.assertEqual(core_invoice.get_standard_rate("19%"), 0.09)

    def test_pdf_replace_supports_webp_image_source(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            target_pdf = root / "target.pdf"
            with fitz.open() as doc:
                doc.new_page(width=300, height=400).insert_text((30, 50), "Page 1")
                doc.save(target_pdf)

            webp_path = root / "repl.webp"
            Image.new("RGB", (200, 300), color=(30, 150, 210)).save(webp_path, format="WEBP")

            res = core_pdf_replace.run_pdf_replace(str(target_pdf), "1", str(webp_path), "")
            self.assertEqual(res["status"], "success", res)
            self.assertTrue(Path(res["data"]["output_path"]).is_file())

    def test_img2pdf_handles_multipage_tiff_and_pa_png(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # 多页 TIFF（2页）
            f1 = Image.new("RGB", (60, 60), color=(255, 0, 0))
            f2 = Image.new("RGB", (60, 60), color=(0, 255, 0))
            tif = root / "01_multi.tiff"
            f1.save(tif, save_all=True, append_images=[f2])

            # PA 透明模式图像转白底 JPEG
            pa_img = Image.new("PA", (40, 40), (0, 0))
            pa_buf = core_img2pdf._pil_frame_to_jpeg_bytes(pa_img)
            with Image.open(pa_buf) as out_pa:
                r, g, b = out_pa.getpixel((20, 20))
                self.assertGreater(r, 240)
                self.assertGreater(g, 240)
                self.assertGreater(b, 240)

            # LA 透明模式 PNG 参与目录打包
            la_png = root / "02_la.png"
            Image.new("LA", (40, 40), (0, 0)).save(la_png)

            res = core_img2pdf.run_img2pdf(str(root), False, True)
            self.assertEqual(res["status"], "success", res)
            out_pdf = Path(res["data"]["output_path"])
            with fitz.open(out_pdf) as doc:
                self.assertEqual(len(doc), 3, "2-page TIFF + 1 PNG should yield 3 PDF pages")

    def test_unlock_returns_output_path_and_uses_owner_password(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            locked = root / "perm.pdf"
            with fitz.open() as doc:
                doc.new_page().insert_text((40, 40), "Protected")
                doc.save(
                    locked,
                    encryption=fitz.PDF_ENCRYPT_AES_256,
                    owner_pw="owner123",
                    user_pw="",
                    permissions=int(fitz.PDF_PERM_PRINT),
                )

            # 不允许空口令但提供了正确 owner_pw 时应解密成功并返回 output_path
            res = core_unlock.run_unlock(str(locked), "owner123", False, True, 0, True)
            self.assertEqual(res["status"], "success", res)
            self.assertIn("output_path", res["data"])
            self.assertTrue(Path(res["data"]["output_path"]).is_file())
            self.assertIn("_unlocked", Path(res["data"]["output_path"]).name)

    def test_diff_handles_control_chars_chartsheet_and_bool_vs_int(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # 1. Word 差异插入段范围不应倒置，且报告写入器自动清洗 \x0b 等 XML 非法控制字符
            d1 = Document()
            d1.add_paragraph("第一行")
            d1.save(root / "a.docx")

            d2 = Document()
            d2.add_paragraph("第一行")
            d2.add_paragraph("新增段落")
            d2.save(root / "b.docx")

            res_w = core_diff.run_diff(str(root / "a.docx"), str(root / "b.docx"), True)
            self.assertEqual(res_w["status"], "success", res_w)
            wb_w = load_workbook(res_w["data"]["output_path"])
            rows_w = list(wb_w.active.values)
            wb_w.close()
            self.assertEqual(rows_w[1][1], "-", f"Insert old range should be '-', got {rows_w[1]}")

            import pandas as pd
            ctrl_report = root / "ctrl_report.xlsx"
            core_diff._write_styled_report(
                ctrl_report,
                pd.DataFrame([{"类型": "replace", "原段落区间": "1", "新段落区间": "1", "原内容": "旧\x0b值", "修改后": "新\x00值"}]),
                is_word=True,
            )
            self.assertTrue(ctrl_report.is_file())

            # 2. Excel 含 Chartsheet 且存在 True vs 1 差异
            w1 = Workbook()
            w1.active["A1"] = True
            cs1 = w1.create_chartsheet("Chart1")
            cs1.add_chart(BarChart())
            w1.save(root / "e1.xlsx")

            w2 = Workbook()
            w2.active["A1"] = 1
            cs2 = w2.create_chartsheet("Chart1")
            cs2.add_chart(BarChart())
            w2.save(root / "e2.xlsx")

            res_e = core_diff.run_diff(str(root / "e1.xlsx"), str(root / "e2.xlsx"), True)
            self.assertEqual(res_e["status"], "success", res_e)
            wb_e = load_workbook(res_e["data"]["output_path"])
            rows_e = list(wb_e.active.values)
            wb_e.close()
            self.assertEqual(len(rows_e), 2, f"True vs 1 diff should be detected, got {rows_e}")
            self.assertEqual(rows_e[1][1], "A1")

    def test_blank_page_section_break_not_misclassified_as_manual_break(self):
        fake_doc = MagicMock()
        fake_prev = MagicMock()
        fake_prev.Text = "\x0c"  # 分节符在 Word 中同样是 \x0c
        fake_doc.Range.return_value = fake_prev

        fake_page_range = MagicMock()
        fake_page_range.Start = 10

        def fake_find(rng, pattern):
            return pattern == "^b"

        with patch.object(core_blank_page, "word_range_find", side_effect=fake_find):
            reason = core_blank_page.detect_layout_blank_reason(fake_doc, fake_page_range, "\x0c")
        self.assertEqual(reason, "section_break")

    def test_word2pdf_accepts_explicit_single_doc_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            doc_file = Path(tmp) / "legacy.doc"
            doc_file.write_bytes(b"doc")
            files = core_word2pdf._collect_input_files(doc_file, False, {".docx"})
            self.assertEqual(files, [doc_file])

    def test_bridge_register_process_terminates_immediately_when_cancelled(self):
        fake_proc = MagicMock()
        fake_proc.poll.return_value = None
        bridge.request_cancel()
        try:
            bridge.register_process(fake_proc)
            fake_proc.terminate.assert_called_once()
        finally:
            bridge.reset_cancel()
            bridge.unregister_process(fake_proc)

    def test_build_modern_collects_rapidocr_and_onnxruntime(self):
        cmd = build_modern.build_pyinstaller_command()
        self.assertIn("--collect-all=rapidocr_onnxruntime", cmd)
        self.assertIn("--collect-all=onnxruntime", cmd)
        self.assertIn("--collect-all=pikepdf", cmd)


if __name__ == "__main__":
    unittest.main()
