import io
import math
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

import fitz
from docx import Document
from openpyxl import Workbook, load_workbook
from PIL import Image

import app_api
import core_blank_page
import core_compress
import core_diff
import core_img2pdf
import core_invoice
import core_ocr
import core_pdf2img
import core_pdf2word
import core_pdf_cleaner
import core_split
import core_word_merge
import core_word_split


class AuditBugfixTests(unittest.TestCase):
    def test_compress_encode_resized_image_high_quality_does_not_fail(self):
        """Regression: Pillow subsampling='keep' used to raise ValueError on resized/PNG images with quality >= 85."""
        img = Image.new("RGB", (400, 300), color=(40, 120, 200))
        encoded = core_compress._encode_image_bytes(img, target_format="JPEG", scale=0.75, quality=90)
        self.assertGreater(len(encoded), 100)
        with Image.open(io.BytesIO(encoded)) as decoded:
            self.assertEqual(decoded.size, (300, 225))
            self.assertEqual(decoded.format, "JPEG")

    def test_compress_rejects_nan_and_inf_target_size(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "sample.pdf"
            with fitz.open() as doc:
                doc.new_page()
                doc.save(pdf)
            for bad in ("nan", "inf", "-inf", math.nan, math.inf):
                res = core_compress.run_compress(str(pdf), bad, "MB")
                self.assertEqual(res["status"], "error", f"Should reject {bad}")

    def test_word_merge_does_not_insert_leading_page_break_on_first_file(self):
        """Regression: idx started at 1 and checked `idx > 0`, inserting a blank page before file #1."""
        with tempfile.TemporaryDirectory(dir=Path.cwd()) as tmp:
            root = Path(tmp)
            (root / "01_a.docx").write_bytes(b"doc1")
            (root / "02_b.docx").write_bytes(b"doc2")
            (root / "ignored.dotx").write_bytes(b"template")

            with patch.object(core_word_merge.ctypes, "windll"), \
                 patch.object(core_word_merge, "pythoncom"), \
                 patch.object(core_word_merge.win32, "DispatchEx") as dispatch:
                word = dispatch.return_value
                merged = word.Documents.Add.return_value
                merged.Content.End = 10

                def save(path, _fmt):
                    Path(path).write_bytes(b"merged")

                merged.SaveAs2.side_effect = save
                res = core_word_merge.run_word_merge(str(root), "out.docx")

                self.assertEqual(res["status"], "success", res)
                # InsertBreak(7) should only be called once (between file 1 and file 2), NOT for file 1.
                self.assertEqual(merged.Range.return_value.InsertBreak.call_count, 1)
                # .dotx must be excluded
                opened = [Path(c.args[0]).name for c in word.Documents.Open.call_args_list]
                self.assertEqual(opened, ["01_a.docx", "02_b.docx"])

    def test_word_split_outline_missing_returns_error_status(self):
        with tempfile.TemporaryDirectory() as tmp:
            docx_path = Path(tmp) / "no_headings.docx"
            doc = Document()
            doc.add_paragraph("Just plain body text.")
            doc.save(docx_path)

            with patch.object(core_word_split._engine, "scan_outline", return_value={}):
                res = core_word_split.get_word_outline(str(docx_path))
            self.assertEqual(res["status"], "error")
            self.assertIsNone(res["recommended"])

    def test_pdf_cleaner_handles_offset_mediabox_and_grayscale(self):
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "offset.pdf"
            with fitz.open() as doc:
                page = doc.new_page(width=400, height=400)
                page.insert_text((120, 200), "CLEAN CONTENT", fontsize=16)
                page.draw_rect(fitz.Rect(0, 0, 12, 400), color=None, fill=(0, 0, 0))
                doc.save(source)

            res = core_pdf_cleaner.run_pdf_cleaner(str(source))
            self.assertEqual(res["status"], "success", res)
            out_pdf = Path(tmp) / "offset_去边.pdf"
            self.assertTrue(out_pdf.exists())
            with fitz.open(out_pdf) as out_doc:
                self.assertIn("CLEAN CONTENT", out_doc[0].get_text())

    def test_diff_deduplicates_merged_word_table_cells(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            for name, text in (("a.docx", "old merged"), ("b.docx", "new merged")):
                doc = Document()
                tbl = doc.add_table(rows=1, cols=3)
                merged_cell = tbl.cell(0, 0).merge(tbl.cell(0, 2))
                merged_cell.text = text
                doc.save(folder / name)

            a_lines = core_diff._read_docx_lines(folder / "a.docx")
            self.assertEqual(len(a_lines), 1, f"Merged cell should appear once, got: {a_lines}")

    def test_diff_excel_sparse_scan_and_non_strict_mode(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            wb1 = Workbook()
            wb1.active["A1"] = "v1"
            wb1.active["Z5000"] = 100
            wb1.save(folder / "a.xlsx")

            wb2 = Workbook()
            wb2.active["A1"] = "v1"
            wb2.active["Z5000"] = 200
            wb2.save(folder / "b.xlsx")

            res = core_diff.run_diff(str(folder / "a.xlsx"), str(folder / "b.xlsx"), True)
            self.assertEqual(res["status"], "success", res)
            report = load_workbook(folder / "b_Excel对比报告.xlsx")
            rows = list(report.active.values)
            report.close()
            self.assertEqual(len(rows), 2)
            self.assertEqual(rows[1], ("Sheet", "Z5000", "100", "200"))

    def test_invoice_tax_rate_supports_5_percent_and_rejects_bogus_ratio(self):
        self.assertEqual(core_invoice.calculate_rate_from_amounts(100.0, 5.0), 0.05)
        self.assertIsNone(core_invoice.calculate_rate_from_amounts(100.0, 42.0))

    def test_ocr_folder_collection_skips_previous_searchable_outputs(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            (folder / "scan1.pdf").write_bytes(b"%PDF")
            (folder / "scan1_可搜索.pdf").write_bytes(b"%PDF")
            (folder / "scan1_可搜索 (1).pdf").write_bytes(b"%PDF")
            collected = core_ocr._collect_pdf_files(folder)
            self.assertEqual([p.name for p in collected], ["scan1.pdf"])

    def test_pdf2img_validates_quality_bounds(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "a.pdf"
            with fitz.open() as doc:
                doc.new_page()
                doc.save(pdf)
            self.assertEqual(core_pdf2img.run_pdf2img(str(pdf), 1000, 0)["status"], "error")
            self.assertEqual(core_pdf2img.run_pdf2img(str(pdf), 1000, 150)["status"], "error")

    def test_pdf2word_validates_dpi_bounds(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "a.pdf"
            with fitz.open() as doc:
                doc.new_page()
                doc.save(pdf)
            self.assertEqual(core_pdf2word.run_pdf2word(str(pdf), "image", 0)["status"], "error")
            self.assertEqual(core_pdf2word.run_pdf2word(str(pdf), "image", "bad")["status"], "error")

    def test_split_validates_parameters_and_encrypted_pdf(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "enc.pdf"
            with fitz.open() as doc:
                doc.new_page().insert_text((50, 50), "secret")
                doc.save(pdf, encryption=fitz.PDF_ENCRYPT_AES_256, user_pw="pw", owner_pw="opw")
            res = core_split.run_split(str(pdf), "split_fixed", 1, 1, 1, 1)
            self.assertEqual(res["status"], "error")
            self.assertIn("加密", res["msg"])

    def test_img2pdf_palette_png_transparency_is_composited_on_white(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "trans.png"
            rgba = Image.new("RGBA", (20, 20), (0, 0, 0, 0))
            pal = rgba.convert("P")
            pal.save(p, transparency=0)
            buf = core_img2pdf._png_to_white_jpeg_bytes(p)
            with Image.open(buf) as out:
                r, g, b = out.getpixel((10, 10))
                self.assertGreater(r, 240)
                self.assertGreater(g, 240)
                self.assertGreater(b, 240)

    def test_blank_page_reports_error_when_all_files_fail(self):
        with tempfile.TemporaryDirectory() as tmp:
            bad_pdf = Path(tmp) / "corrupt.pdf"
            bad_pdf.write_bytes(b"not a pdf")
            res = core_blank_page.run_rm_blank(str(bad_pdf))
            self.assertEqual(res["status"], "error", res)

    def test_system_status_api_returns_runtime_health(self):
        res = app_api.get_system_status()
        self.assertEqual(res["status"], "success")
        self.assertIn("version", res["data"])
        self.assertIn("runtimes", res["data"])
        for key in ("office", "ghostscript", "pymupdf", "ocr"):
            self.assertIn(key, res["data"]["runtimes"])
            self.assertIn("ok", res["data"]["runtimes"][key])

    def test_word_merge_prefers_clipboard_free_insert_file(self):
        with tempfile.TemporaryDirectory(dir=Path.cwd()) as tmp:
            root = Path(tmp)
            (root / "01.docx").write_bytes(b"doc1")
            (root / "02.docx").write_bytes(b"doc2")

            with patch.object(core_word_merge.ctypes, "windll") as windll, \
                 patch.object(core_word_merge, "pythoncom"), \
                 patch.object(core_word_merge.win32, "DispatchEx") as dispatch:
                word = dispatch.return_value
                merged = word.Documents.Add.return_value
                merged.Content.End = 10

                def save(path, _fmt):
                    Path(path).write_bytes(b"merged")

                merged.SaveAs2.side_effect = save
                res = core_word_merge.run_word_merge(str(root), "out.docx")
                self.assertEqual(res["status"], "success", res)
                self.assertEqual(merged.Range.return_value.InsertFile.call_count, 2)
                windll.user32.OpenClipboard.assert_not_called()

    def test_inspect_path_returns_pdf_metadata_and_folder_summary(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            pdf = folder / "demo.pdf"
            with fitz.open() as doc:
                doc.new_page()
                doc.new_page()
                doc.new_page()
                doc.save(pdf)
            (folder / "notes.docx").write_bytes(b"docx")

            file_res = app_api.inspect_path(str(pdf))
            self.assertEqual(file_res["status"], "success")
            self.assertEqual(file_res["data"]["pages"], 3)
            self.assertIn("3 页", file_res["data"]["summary"])

            dir_res = app_api.inspect_path(str(folder))
            self.assertEqual(dir_res["status"], "success")
            self.assertEqual(dir_res["data"]["pdf_count"], 1)
            self.assertEqual(dir_res["data"]["word_count"], 1)

    def test_batch_folder_mode_for_split_and_pdf2img(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            for name in ("a.pdf", "b.pdf"):
                with fitz.open() as doc:
                    doc.new_page().insert_text((30, 30), name)
                    doc.new_page().insert_text((30, 30), name + " p2")
                    doc.save(folder / name)

            split_res = core_split.run_split(str(folder), "split_fixed", 1, 1, 1, 1)
            self.assertEqual(split_res["status"], "success", split_res)
            self.assertTrue((folder / "a_split_fixed").is_dir())
            self.assertTrue((folder / "b_split_fixed").is_dir())

            img_res = core_pdf2img.run_pdf2img(str(folder), 200, 85)
            self.assertEqual(img_res["status"], "success", img_res)
            self.assertTrue((folder / "a_images" / "0001.jpg").exists())
            self.assertTrue((folder / "b_images" / "0002.jpg").exists())

    def test_cancel_signal_stops_batch_task_cleanly(self):
        import bridge
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            pdf = folder / "sample.pdf"
            with fitz.open() as doc:
                doc.new_page()
                doc.save(pdf)
            bridge.request_cancel()
            try:
                res = core_split.run_split(str(folder), "split_fixed", 1, 1, 1, 1)
                self.assertEqual(res["status"], "cancelled")
            finally:
                bridge.reset_cancel()

    def test_lazy_module_map_covers_all_core_entrypoints(self):
        for fn_name in (
            "run_rm_blank", "run_pdf2word", "run_split", "get_word_outline",
            "run_word_split", "run_word_merge", "run_unlock", "run_compress",
            "run_img2pdf", "run_word2pdf", "run_pdf2img", "run_invoice",
            "run_diff", "run_ocr", "run_pdf_cleaner", "run_pdf_replace",
        ):
            self.assertIn(fn_name, app_api.LAZY_MODULE_MAP)
            self.assertIsNotNone(app_api._resolve_exposed_function(fn_name))

    def test_single_file_tools_return_exact_file_not_parent_directory(self):
        """Audit regression: single-file output_path must not return parent folder (e.g. Desktop)."""
        import core_pdf_replace
        import core_word2pdf

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # 1. core_blank_page single PDF
            pdf = root / "doc.pdf"
            with fitz.open() as doc:
                doc.new_page().insert_text((30, 30), "Hello")
                doc.save(pdf)
            res_blank = core_blank_page.run_rm_blank(str(pdf))
            self.assertEqual(res_blank["status"], "success")
            self.assertEqual(Path(res_blank["data"]["output_path"]).resolve(), pdf.resolve())

            # 2. core_pdf_replace single PDF
            repl = root / "repl.pdf"
            with fitz.open() as doc:
                doc.new_page().insert_text((30, 30), "Replaced")
                doc.save(repl)
            res_rep = core_pdf_replace.run_pdf_replace(str(pdf), "1", str(repl), "1")
            self.assertEqual(res_rep["status"], "success")
            rep_out = Path(res_rep["data"]["output_path"]).resolve()
            self.assertTrue(rep_out.is_file(), f"Expected file, got {rep_out}")
            self.assertNotEqual(rep_out, root.resolve())

            # 3. core_word2pdf single file
            src_docx = root / "single.docx"
            src_docx.touch()

            class FakeDoc:
                TablesOfContents = type("ToCs", (), {"Count": 0})()
                def Repaginate(self): pass
                def Close(self, *args): pass
                def ExportAsFixedFormat(self, path, *args, **kwargs):
                    Path(path).write_bytes(b"%PDF-1.4")

            class FakeWord:
                def __init__(self, *_a, **_kw):
                    self.AutomationSecurity = None
                    self.Options = type("Opt", (), {})()
                    self.Documents = self
                def Open(self, *args, **kwargs):
                    return FakeDoc()
                def Quit(self, *args): pass

            with patch.object(core_word2pdf.ComManager, "init"), \
                 patch.object(core_word2pdf.ComManager, "uninit"), \
                 patch.object(core_word2pdf.win32com.client, "DispatchEx", side_effect=FakeWord):
                res_w2p = core_word2pdf.run_word2pdf(str(src_docx), False, False, False, "标题", False)
            self.assertEqual(res_w2p["status"], "success", res_w2p)
            w2p_out = Path(res_w2p["data"]["output_path"]).resolve()
            self.assertTrue(w2p_out.is_file(), f"Expected single PDF output, got {w2p_out}")
            self.assertEqual(w2p_out.name, "single.pdf")

    def test_per_page_cancellation_in_cleaner_and_pdf2word(self):
        import bridge
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "pages.pdf"
            with fitz.open() as doc:
                for i in range(3):
                    doc.new_page().insert_text((30, 30), f"Page {i + 1}")
                doc.save(pdf)

            bridge.request_cancel()
            try:
                self.assertEqual(core_pdf_cleaner.run_pdf_cleaner(str(pdf))["status"], "cancelled")
                self.assertEqual(core_pdf2word.run_pdf2word(str(pdf), "image", 72)["status"], "cancelled")
            finally:
                bridge.reset_cancel()

    def test_ocr_hidden_subprocess_respects_cancel_signal(self):
        import bridge
        import subprocess
        bridge.request_cancel()
        try:
            with core_ocr.hidden_subprocess_windows():
                with self.assertRaises(RuntimeError):
                    subprocess.Popen(["cmd", "/c", "echo", "hi"])
        finally:
            bridge.reset_cancel()

    def test_all_primary_tool_inputs_have_path_meta_elements(self):
        html = (Path(__file__).resolve().parent.parent / "web" / "index.html").read_text(encoding="utf-8")
        for input_id in (
            "p2w-path", "rmblank-path", "pdfclean-path", "pdfreplace-target",
            "pdfreplace-source", "split-path", "wsplit-path", "wmerge-dir",
            "unlock-path", "comp-path", "ocr-path", "i2p-path", "w2p-path",
            "p2i-path", "inv-path", "diff-f1", "diff-f2",
        ):
            self.assertIn(f'id="meta-{input_id}"', html, f"Missing metadata preview element for {input_id}")


if __name__ == "__main__":
    unittest.main()
