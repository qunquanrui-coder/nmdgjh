# -*- coding: utf-8 -*-
import io
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import MagicMock, patch

import fitz
import openpyxl
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches
from PIL import Image, ImageDraw

import com_office
import core_blank_page
import core_compress
import core_diff
import core_pdf_merge
import core_pdf_watermark
import core_pipeline
import core_split
import core_tender_check
import core_word2pdf
import core_word_format
import core_word_merge


def _png_bytes(w: int, h: int, color=(60, 120, 200), noisy: bool = False) -> bytes:
    im = Image.new("RGB", (w, h), color)
    if noisy:
        draw = ImageDraw.Draw(im)
        for y in range(0, h, 3):
            for x in range(0, w, 5):
                draw.point((x, y), fill=((x * 37 + y * 13) % 255, (x * 11 + y * 29) % 255, (x * 7 + y * 41) % 255))
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return buf.getvalue()


def _jpeg_bytes(w: int, h: int, seed: int = 0) -> bytes:
    im = Image.new("RGB", (w, h), (240, 240, 240))
    draw = ImageDraw.Draw(im)
    for y in range(0, h, 2):
        for x in range(0, w, 2):
            draw.point((x, y), fill=((x * 17 + seed * 31) % 255, (y * 23 + seed * 19) % 255, ((x + y) * 13 + seed) % 255))
    buf = io.BytesIO()
    im.save(buf, format="JPEG", quality=95)
    return buf.getvalue()


class V260FeaturesTests(unittest.TestCase):
    def test_tender_check_and_sanitize_docx_full_cycle(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "测试标书.docx"
            doc = Document()
            doc.core_properties.author = "张三-旧公司"
            doc.core_properties.last_modified_by = "李四"
            doc.sections[0].header.paragraphs[0].text = "旧甲方有限公司投标文件"

            doc.add_paragraph("本项目严格响应技术规范，但此处待补充具体参数，日期 202X年，编号 XXX。")

            # 含未接受修订 (w:ins + w:del + w:rPrChange) 与隐藏文字 (w:vanish)
            p_rev = doc.add_paragraph()
            p_rev._element.append(
                parse_xml(
                    f'<w:ins {nsdecls("w")} w:id="1" w:author="审稿人">'
                    f'<w:r><w:rPr><w:rPrChange w:id="9" w:author="A"><w:rPr/></w:rPrChange></w:rPr><w:t>保留新增条款</w:t></w:r>'
                    f'</w:ins>'
                )
            )
            p_rev._element.append(
                parse_xml(
                    f'<w:del {nsdecls("w")} w:id="2" w:author="审稿人">'
                    f'<w:r><w:delText>应彻底删除草稿</w:delText></w:r>'
                    f'</w:del>'
                )
            )
            p_rev._element.append(
                parse_xml(
                    f'<w:r {nsdecls("w")}><w:rPr><w:vanish/></w:rPr><w:t>隐藏内部备注</w:t></w:r>'
                )
            )

            # 低清图片：50x50px 拉伸显示到 4 英寸（有效 DPI = 12.5 < 100）
            p_img = doc.add_paragraph()
            p_img.add_run().add_picture(io.BytesIO(_png_bytes(50, 50)), width=Inches(4.0))

            # 注入批注锚点
            p_cm = doc.add_paragraph("需核对报价")
            p_cm._element.insert(0, parse_xml(f'<w:commentRangeStart {nsdecls("w")} w:id="0"/>'))
            p_cm._element.append(parse_xml(f'<w:commentRangeEnd {nsdecls("w")} w:id="0"/>'))
            p_cm._element.append(parse_xml(f'<w:r {nsdecls("w")}><w:commentReference w:id="0"/></w:r>'))

            raw_docx = Path(td) / "raw.docx"
            doc.save(str(raw_docx))

            # 在 ZIP 中注入 Company、custom.xml 与 word/comments.xml
            with zipfile.ZipFile(str(raw_docx), "r") as zin, zipfile.ZipFile(str(src), "w", zipfile.ZIP_DEFLATED) as zout:
                for it in zin.infolist():
                    data = zin.read(it.filename)
                    if it.filename == "docProps/app.xml":
                        data = data.replace(b"</Properties>", "<Company>旧秘密公司</Company></Properties>".encode("utf-8"))
                    zout.writestr(it, data)
                zout.writestr(
                    "docProps/custom.xml",
                    '<?xml version="1.0" encoding="UTF-8"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Secret"><vt:lpwstr xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">x</vt:lpwstr></property></Properties>',
                )
                zout.writestr(
                    "word/comments.xml",
                    f'<?xml version="1.0" encoding="UTF-8"?><w:comments {nsdecls("w")}><w:comment w:id="0" w:author="内部审核"><w:p><w:r><w:t>旧甲方价格要核实</w:t></w:r></w:p></w:comment></w:comments>',
                )

            chk = core_tender_check.run_tender_check(
                str(src),
                {
                    "blacklist_terms": "旧甲方有限公司, 禁止词",
                    "required_terms": "2026新项目招标编号",
                    "min_dpi": 100,
                    "export_report": True,
                },
            )
            self.assertEqual(chk["status"], "success", chk)
            cats = {it["category"] for it in chk["data"]["issues"]}
            self.assertIn("黑名单/旧项目残留", cats)
            self.assertIn("必需信息缺失", cats)
            self.assertIn("未填占位符", cats)
            self.assertIn("未接受修订痕迹", cats)
            self.assertIn("残留 Word 批注", cats)
            self.assertIn("隐藏文字风险", cats)
            self.assertIn("元数据隐私残留", cats)
            self.assertIn("低清模糊图片", cats)
            rep_xlsx = Path(chk["data"]["output_path"])
            self.assertTrue(rep_xlsx.is_file())
            wb = openpyxl.load_workbook(str(rep_xlsx))
            try:
                self.assertEqual(wb.sheetnames, ["体检汇总", "风险明细"])
            finally:
                wb.close()

            # 执行一键脱敏清理
            san = core_tender_check.run_tender_sanitize(str(src))
            self.assertEqual(san["status"], "success", san)
            san_path = Path(san["data"]["output_path"])
            self.assertTrue(san_path.is_file())

            out_doc = Document(str(san_path))
            self.assertEqual(out_doc.core_properties.author, "")
            self.assertEqual(out_doc.core_properties.last_modified_by, "")
            joined = "\n".join(p.text for p in out_doc.paragraphs)
            self.assertIn("保留新增条款", joined)
            self.assertNotIn("应彻底删除草稿", joined)
            with zipfile.ZipFile(str(san_path), "r") as zf:
                names = set(zf.namelist())
                self.assertNotIn("docProps/custom.xml", names)
                self.assertNotIn("word/comments.xml", names)
                if "docProps/app.xml" in names:
                    self.assertNotIn(b"Company", zf.read("docProps/app.xml"))

            # 复检脱敏产物：不再有修订、批注和元数据残留
            rechk = core_tender_check.run_tender_check(
                str(san_path),
                {"check_placeholders": False, "check_low_res_images": False, "export_report": False},
            )
            re_cats = {it["category"] for it in rechk["data"]["issues"]}
            self.assertNotIn("未接受修订痕迹", re_cats)
            self.assertNotIn("残留 Word 批注", re_cats)
            self.assertNotIn("元数据隐私残留", re_cats)

    def test_tender_check_and_sanitize_pdf_preserves_links_and_toc(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "标书.pdf"
            doc = fitz.open()
            p1 = doc.new_page(width=595, height=842)
            p1.insert_text((60, 80), "OldClientCorp tender draft TODO", fontsize=12)
            p2 = doc.new_page(width=595, height=842)
            p2.insert_text((60, 80), "Chapter 2 content", fontsize=12)
            doc[0].insert_link({"kind": fitz.LINK_GOTO, "from": fitz.Rect(60, 100, 180, 120), "page": 1})
            doc[0].add_text_annot((100, 150), "内部审阅批注")
            doc.new_page(width=595, height=842)  # 空白页
            doc.set_metadata({"author": "SecretAuthor", "creator": "Microsoft Word"})
            doc.set_toc([[1, "第一章", 1], [1, "第二章", 2]])
            doc.save(str(src))
            doc.close()

            chk = core_tender_check.run_tender_check(
                str(src),
                {"blacklist_terms": "OldClientCorp", "export_report": False},
            )
            self.assertEqual(chk["status"], "success", chk)
            cats = {it["category"] for it in chk["data"]["issues"]}
            self.assertIn("黑名单/旧项目残留", cats)
            self.assertIn("未填占位符", cats)
            self.assertIn("元数据隐私残留", cats)
            self.assertIn("残留审阅批注", cats)
            self.assertIn("疑似空白页", cats)

            san = core_tender_check.run_tender_sanitize(str(src))
            self.assertEqual(san["status"], "success", san)
            with fitz.open(san["data"]["output_path"]) as out:
                self.assertEqual((out.metadata or {}).get("author") or "", "")
                self.assertEqual((out.metadata or {}).get("creator") or "", "")
                self.assertEqual(len(list(out[0].annots() or [])), 0)
                # 超链接与目录书签必须完整保留
                self.assertEqual(len(out[0].get_links()), 1)
                self.assertEqual(len(out.get_toc()), 2)

    def test_word_format_v260_table_layout_images_and_header_footer(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "标书排版.docx"
            doc = Document()
            doc.add_heading("第一章 项目概述", level=1)
            # 超宽表格（列宽总和 14000 twips > A4 版心 9026 twips）
            tbl = doc.add_table(rows=3, cols=2)
            tbl_grid = tbl._tbl.find(qn("w:tblGrid"))
            for gc in tbl_grid.findall(qn("w:gridCol")):
                gc.set(qn("w:w"), "7000")
            tbl.cell(0, 0).text = "参数项"
            tbl.cell(0, 1).text = "响应值"
            tbl.cell(1, 0).text = "响应速度"
            tbl.cell(1, 1).text = "优"

            # 超宽图片（8 英寸 > A4 版心）放入纯图段落并带首行缩进与固定行距
            p_img = doc.add_paragraph()
            p_img.add_run().add_picture(io.BytesIO(_png_bytes(800, 400)), width=Inches(8.0))
            p_img_pPr = p_img._element.get_or_add_pPr()
            p_img_pPr.append(parse_xml(f'<w:spacing {nsdecls("w")} w:line="560" w:lineRule="exact"/>'))
            doc.save(str(src))

            res = core_word_format.run_word_format(
                str(src),
                {
                    "preset": "tender",
                    "tables": {
                        "enabled": True,
                        "bold_header": True,
                        "repeat_header": True,
                        "prevent_row_split": True,
                        "autofit_width": True,
                    },
                    "images": {
                        "enabled": True,
                        "max_width_pct": 85,
                        "scale_mode": "shrink_only",
                        "center_align": True,
                    },
                    "header_footer": {
                        "enabled": True,
                        "header_text": "2026智慧政务项目投标文件",
                        "header_align": "center",
                        "page_number_format": "x_of_y",
                        "skip_first_page": True,
                    },
                },
            )
            self.assertEqual(res["status"], "success", res)
            out = Document(res["data"]["output_path"])

            # 1) 表格防断页、跨页重复表头、超宽缩放至版心内
            t_el = out.tables[0]._tbl
            self.assertEqual(t_el.find(qn("w:tblPr")).find(qn("w:tblW")).get(qn("w:type")), "pct")
            self.assertEqual(t_el.find(qn("w:tblPr")).find(qn("w:tblLayout")).get(qn("w:type")), "autofit")
            grid_sum = sum(int(gc.get(qn("w:w"))) for gc in t_el.find(qn("w:tblGrid")).findall(qn("w:gridCol")))
            self.assertLessEqual(grid_sum, 9100)
            self.assertIsNotNone(out.tables[0].rows[0]._tr.find(qn("w:trPr")).find(qn("w:tblHeader")))
            for row in out.tables[0].rows:
                self.assertIsNotNone(row._tr.find(qn("w:trPr")).find(qn("w:cantSplit")))

            # 2) 图片等比缩至 <= 85% 版心且居中、清除首行缩进、降级 atLeast
            p_out_img = [p for p in out.paragraphs if p._element.find(f".//{qn('w:drawing')}") is not None][0]
            ext_el = p_out_img._element.find(f".//{{{core_word_format._WP_NS}}}extent")
            cx, cy = int(ext_el.get("cx")), int(ext_el.get("cy"))
            self.assertLess(cx, int(8.0 * 914400))
            self.assertAlmostEqual(cx / cy, 2.0, delta=0.05)
            pPr = p_out_img._element.find(qn("w:pPr"))
            self.assertEqual(pPr.find(qn("w:jc")).get(qn("w:val")), "center")
            self.assertEqual(pPr.find(qn("w:ind")).get(qn("w:firstLineChars")), "0")
            self.assertEqual(pPr.find(qn("w:spacing")).get(qn("w:lineRule")), "atLeast")

            # 3) 页眉与动态 PAGE/NUMPAGES 域 + 首页跳过
            sec0 = out.sections[0]
            self.assertTrue(sec0.different_first_page_header_footer)
            self.assertIn("2026智慧政务项目投标文件", sec0.header.paragraphs[0].text)
            ftr_xml = sec0.footer._element.xml
            self.assertIn("PAGE", ftr_xml)
            self.assertIn("NUMPAGES", ftr_xml)

    def test_split_by_size_and_bookmark_preservation(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "big.pdf"
            doc = fitz.open()
            for i in range(6):
                page = doc.new_page(width=595, height=842)
                page.insert_image(fitz.Rect(20, 20, 575, 822), stream=_jpeg_bytes(900, 900, seed=i + 1))
            doc.set_toc([
                [1, "第一章", 1],
                [2, "1.1 节", 2],
                [1, "第二章", 4],
                [2, "2.1 节", 5],
            ])
            doc.save(str(src))
            doc.close()

            total_mb = src.stat().st_size / (1024 * 1024)
            limit_mb = max(0.25, round(total_mb / 2.2, 2))
            res = core_split.run_split(str(src), "split_size", 1, 1, 1, 1, max_mb=limit_mb)
            self.assertEqual(res["status"], "success", res)
            out_dir = Path(res["data"]["output_path"])
            parts = sorted(out_dir.glob("*.pdf"))
            self.assertGreaterEqual(len(parts), 2)

            recovered_titles = []
            for p in parts:
                self.assertLessEqual(p.stat().st_size, int(limit_mb * 1024 * 1024 * 1.05))
                with fitz.open(str(p)) as pd:
                    recovered_titles.extend(row[1] for row in pd.get_toc())
            self.assertIn("第一章", recovered_titles)
            self.assertIn("第二章", recovered_titles)

    def test_com_office_wps_fallback_and_word2pdf_word_merge_options(self):
        # 1) WPS 回退测试：Word.Application 报类未注册 -> 自动回退 KWPS.Application
        calls = []

        def fake_dispatch(prog_id):
            calls.append(prog_id)
            if prog_id == "Word.Application":
                err = RuntimeError("无效的类字符串")
                err.hresult = -2147221005
                raise err
            return f"APP:{prog_id}"

        app, matched = com_office.dispatch_word_app(fake_dispatch)
        self.assertEqual(matched, "KWPS.Application")
        self.assertEqual(app, "APP:KWPS.Application")
        self.assertEqual(calls, ["Word.Application", "KWPS.Application"])

        # 非类未注册错误立即透传不掩盖
        def fake_perm_err(_prog_id):
            raise PermissionError("access denied")

        with self.assertRaises(PermissionError):
            com_office.dispatch_word_app(fake_perm_err)

        # 2) core_word2pdf: 修订预警 + include_markup(Item=7) + excel_fit_width
        exported_items = []
        excel_ps = MagicMock()
        fake_sheet = MagicMock(Visible=-1, PageSetup=excel_ps)
        fake_wb = MagicMock(Worksheets=[fake_sheet])

        def fake_export_excel(_fmt, out_path, **_kw):
            Path(out_path).write_bytes(b"%PDF-1.4\n%%EOF\n")

        fake_wb.ExportAsFixedFormat.side_effect = fake_export_excel

        class _FakeComCollection:
            def __init__(self, items):
                self._items = list(items)
                self.Count = len(self._items)

            def __iter__(self):
                return iter(self._items)

        fake_doc = MagicMock()
        fake_doc.Revisions.Count = 2
        fake_doc.Comments.Count = 1
        fake_doc.TablesOfContents = _FakeComCollection([])
        fake_tof = MagicMock()
        fake_doc.TablesOfFigures = _FakeComCollection([fake_tof])

        def fake_export_word(out_path, _fmt, **kw):
            exported_items.append(kw.get("Item"))
            Path(out_path).write_bytes(b"%PDF-1.4\n%%EOF\n")

        fake_doc.ExportAsFixedFormat.side_effect = fake_export_word
        fake_word_app = MagicMock()
        fake_word_app.Documents.Open.return_value = fake_doc
        fake_excel_app = MagicMock()
        fake_excel_app.Workbooks.Open.return_value = fake_wb

        def dispatch_both(prog_id):
            return fake_word_app if "Word" in prog_id else fake_excel_app

        with tempfile.TemporaryDirectory() as td:
            d1 = Path(td) / "a.docx"
            x1 = Path(td) / "b.xlsx"
            Document().save(str(d1))
            openpyxl.Workbook().save(str(x1))
            with patch.object(core_word2pdf.win32com.client, "DispatchEx", side_effect=dispatch_both):
                r = core_word2pdf.run_word2pdf(td, False, True, True, "标题", False, include_markup=True, excel_fit_width=True)
            self.assertEqual(r["status"], "success", r)
            self.assertEqual(exported_items, [7])
            fake_tof.Update.assert_called_once()
            self.assertFalse(excel_ps.Zoom)
            self.assertEqual(excel_ps.FitToPagesWide, 1)
            self.assertFalse(excel_ps.FitToPagesTall)

        # 3) core_word_merge: break_type='section' (2), insert_filename_heading=False, update_fields=True
        breaks = []
        inserted_texts = []
        fake_rng = MagicMock()
        fake_rng.InsertBreak.side_effect = lambda code: breaks.append(code)
        type(fake_rng).Text = property(lambda self: "", lambda self, v: inserted_texts.append(v))
        fake_merged = MagicMock()
        fake_merged.Content.End = 2
        fake_merged.Range.return_value = fake_rng
        fake_merged.TablesOfContents = []
        fake_merged.TablesOfFigures = []

        def fake_save_as2(out_path, _fmt):
            Path(out_path).write_bytes(b"PK\x03\x04")

        fake_merged.SaveAs2.side_effect = fake_save_as2
        fake_wm_app = MagicMock()
        fake_wm_app.Documents.Add.return_value = fake_merged
        fake_wm_app.Documents.Open.return_value = MagicMock()

        with tempfile.TemporaryDirectory() as td:
            Document().save(str(Path(td) / "01_封面.docx"))
            Document().save(str(Path(td) / "02_正文.docx"))
            with patch.object(core_word_merge.win32, "DispatchEx", return_value=fake_wm_app):
                rm = core_word_merge.run_word_merge(td, "merged.docx", insert_filename_heading=False, break_type="section", update_fields=True)
            self.assertEqual(rm["status"], "success", rm)
            self.assertEqual(breaks, [2])
            self.assertEqual(inserted_texts, [])
            fake_merged.Fields.Update.assert_called_once()
            self.assertGreaterEqual(fake_merged.Repaginate.call_count, 1)

    def test_watermark_skip_n_stamp_pos_diff_pdf_and_blank_scanned_and_merge_pad(self):
        with tempfile.TemporaryDirectory() as td:
            # 1) 水印跳过前 2 页 + 跳过页不加水印 + 角标定位 + 底层水印
            wm_pdf = Path(td) / "wm.pdf"
            doc = fitz.open()
            for i in range(4):
                p = doc.new_page(width=595, height=842)
                p.insert_text((60, 80), f"Page {i + 1}", fontsize=12)
            doc.save(str(wm_pdf))
            doc.close()

            rwm = core_pdf_watermark.run_pdf_watermark(
                str(wm_pdf),
                mode="text",
                text="正本",
                opacity=0.6,
                font_size=32,
                angle=0,
                tiled=False,
                add_page_num=True,
                skip_pages=2,
                skip_watermark_on_skipped=True,
                stamp_position="top_right",
                page_num_font_size=12,
                underlay=True,
            )
            self.assertEqual(rwm["status"], "success", rwm)
            with fitz.open(rwm["data"]["output_path"]) as out:
                # 前 2 页无水印图且无页码；第 3~4 页有水印图与 1/2, 2/2 页码
                self.assertEqual(len(out[0].get_images()), 0)
                self.assertEqual(len(out[1].get_images()), 0)
                self.assertEqual(len(out[2].get_images()), 1)
                self.assertNotIn("共 2 页", out[0].get_text())
                self.assertIn("第 1 页 / 共 2 页", out[2].get_text())
                self.assertIn("第 2 页 / 共 2 页", out[3].get_text())

            # 2) PDF 差异比对 + Word 页眉比对
            pdf_a = Path(td) / "v1.pdf"
            pdf_b = Path(td) / "v2.pdf"
            for p_file, txt in ((pdf_a, "招标上限价 100 万元"), (pdf_b, "招标上限价 120 万元")):
                d = fitz.open()
                d.new_page().insert_text((50, 80), txt, fontsize=12)
                d.save(str(p_file))
                d.close()
            rd = core_diff.run_diff(str(pdf_a), str(pdf_b), True)
            self.assertEqual(rd["status"], "success", rd)
            wb = openpyxl.load_workbook(rd["data"]["output_path"])
            try:
                ws = wb["差异报告"]
                self.assertTrue(ws.cell(2, 4).alignment.wrap_text)
                self.assertIn("100", str(ws.cell(2, 4).value))
                self.assertIn("120", str(ws.cell(2, 5).value))
            finally:
                wb.close()

            # Word 页眉差异检查
            wa, wb_docx = Path(td) / "ha.docx", Path(td) / "hb.docx"
            da = Document()
            da.sections[0].header.paragraphs[0].text = "招标编号 ZB-001"
            da.add_paragraph("相同正文")
            da.save(str(wa))
            db = Document()
            db.sections[0].header.paragraphs[0].text = "招标编号 ZB-002"
            db.add_paragraph("相同正文")
            db.save(str(wb_docx))
            rd_w = core_diff.run_diff(str(wa), str(wb_docx), True)
            self.assertEqual(rd_w["status"], "success", rd_w)
            self.assertIn("1 处差异", rd_w["msg"])
            wb_w = openpyxl.load_workbook(rd_w["data"]["output_path"])
            try:
                ws_w = wb_w["差异报告"]
                self.assertEqual(str(ws_w.cell(2, 2).value), "2")
                self.assertNotIn("页", str(ws_w.cell(2, 2).value))
                self.assertFalse(str(ws_w.cell(2, 4).value).startswith("[P"))
                self.assertFalse(str(ws_w.cell(2, 5).value).startswith("[P"))
            finally:
                wb_w.close()

            # 3) 扫描版 PDF 空白页检测开关
            scan_pdf = Path(td) / "scan.pdf"
            sd = fitz.open()
            p_content = sd.new_page(width=400, height=600)
            p_content.insert_text((50, 100), "Real content page", fontsize=14)
            p_blank_img = sd.new_page(width=400, height=600)
            # 纯白扫描图（边缘带一点扫描黑线，内区全白）
            white_im = Image.new("RGB", (400, 600), (255, 255, 255))
            ImageDraw.Draw(white_im).rectangle((0, 0, 5, 599), fill=(20, 20, 20))
            buf = io.BytesIO()
            white_im.save(buf, format="PNG")
            p_blank_img.insert_image(fitz.Rect(0, 0, 400, 600), stream=buf.getvalue())
            sd.save(str(scan_pdf))
            sd.close()

            prev_off = core_blank_page.preview_pdf_blank_pages(str(scan_pdf), 120, detect_scanned_blank=False)
            self.assertEqual(len(prev_off["data"]["candidates"]), 0)
            prev_on = core_blank_page.preview_pdf_blank_pages(str(scan_pdf), 120, detect_scanned_blank=True)
            self.assertEqual([c["page"] for c in prev_on["data"]["candidates"]], [2])

            # 4) PDF 合并双面装订偶数页补白
            m1, m2 = Path(td) / "c1.pdf", Path(td) / "c2.pdf"
            d1 = fitz.open()
            for _ in range(3):
                d1.new_page(width=400, height=600)
            d1.save(str(m1))
            d1.close()
            d2 = fitz.open()
            for _ in range(2):
                d2.new_page(width=400, height=600)
            d2.save(str(m2))
            d2.close()
            rm_pad = core_pdf_merge.run_pdf_merge([str(m1), str(m2)], "duplex.pdf", True, 0, pad_even_pages=True)
            self.assertEqual(rm_pad["status"], "success", rm_pad)
            with fitz.open(rm_pad["data"]["output_path"]) as mout:
                self.assertEqual(len(mout), 6)
                toc = mout.get_toc()
                self.assertEqual(toc[0][2], 1)
                self.assertEqual(toc[1][2], 5)

    def test_compress_encrypted_early_fail_ascii_staging_smask_and_pipeline_batch_w2p_sanitize(self):
        with tempfile.TemporaryDirectory() as td:
            # 1) 加密 PDF 压缩早失败
            enc = Path(td) / "密文.pdf"
            ed = fitz.open()
            ed.new_page().insert_text((40, 60), "secret")
            ed.save(str(enc), encryption=fitz.PDF_ENCRYPT_AES_256, user_pw="1234", owner_pw="5678")
            ed.close()
            r_enc = core_compress.run_compress(str(enc), 1, "MB", True)
            self.assertEqual(r_enc["status"], "error")
            self.assertIn("加密", r_enc["msg"])

            # 2) GS 非 ASCII 中文路径暂存
            cn_pdf = Path(td) / "标书中文名.pdf"
            cn_pdf.write_bytes(b"%PDF-1.4\n")
            staged = core_compress._stage_ascii_gs_input(cn_pdf, Path(td))
            self.assertTrue(staged.name.isascii())

            # 3) Word 智能压缩内存估算通路
            w_big = Path(td) / "big_img.docx"
            wd = Document()
            wd.add_paragraph("测试压缩")
            wd.add_paragraph().add_run().add_picture(io.BytesIO(_png_bytes(1200, 900, noisy=True)), width=Inches(5.0))
            wd.save(str(w_big))
            r_wc = core_compress.run_compress(str(w_big), 80, "KB", True)
            self.assertEqual(r_wc["status"], "success", r_wc)
            self.assertTrue(Path(r_wc["data"]["output_path"]).is_file())

            # 4) 流水线 word2pdf 批复用 + sanitize（先清 Word 修订/批注，后清导出 PDF 元数据）
            d1, d2 = Path(td) / "01_技术标.docx", Path(td) / "02_商务标.docx"
            for dp in (d1, d2):
                d = Document()
                d.core_properties.author = "OldAuthor"
                p = d.add_paragraph("正文")
                p._element.append(
                    parse_xml(f'<w:del {nsdecls("w")} w:id="1" w:author="X"><w:r><w:delText>删除草稿</w:delText></w:r></w:del>')
                )
                d.save(str(dp))

            w2p_calls = []

            def fake_batch_w2p(in_path, *_args, **_kw):
                w2p_calls.append(in_path)
                in_p = Path(in_path)
                files = list(in_p.glob("*.docx")) if in_p.is_dir() else [in_p]
                for f in files:
                    # 校验预清理已提前移除 w:del
                    with zipfile.ZipFile(str(f), "r") as zf:
                        self.assertNotIn(b"w:del", zf.read("word/document.xml"))
                    pdf_out = f.with_suffix(".pdf")
                    pd = fitz.open()
                    pd.new_page().insert_text((50, 80), f"Converted {f.stem}")
                    pd.set_metadata({"author": "WordAutoStamp", "creator": "Microsoft Word"})
                    pd.save(str(pdf_out))
                    pd.close()
                return {"status": "success", "msg": "ok", "data": {"output_path": str(in_p)}}

            with patch.object(core_word2pdf, "run_word2pdf", side_effect=fake_batch_w2p):
                rp = core_pipeline.run_pipeline([str(d1), str(d2)], ["word2pdf", "sanitize"])
            self.assertEqual(rp["status"], "success", rp)
            # 2 份 Word 仅触发 1 次批处理 run_word2pdf（复用单一 Word COM 实例）
            self.assertEqual(len(w2p_calls), 1)
            out_dir = Path(rp["data"]["output_path"])
            out_pdfs = sorted(out_dir.glob("*.pdf"))
            self.assertEqual(len(out_pdfs), 2)
            for op in out_pdfs:
                with fitz.open(str(op)) as pd:
                    self.assertEqual((pd.metadata or {}).get("author") or "", "")
                    self.assertEqual((pd.metadata or {}).get("creator") or "", "")

    def test_audit_regressions_tender_and_word_format(self):
        with tempfile.TemporaryDirectory() as td:
            # 1) PDF 印章/手写签批保护：Stamp 仅记为「提示」且脱敏绝不误删电子公章
            seal_pdf = Path(td) / "seal.pdf"
            sd = fitz.open()
            sp = sd.new_page(width=595, height=842)
            sp.insert_text((50, 80), "正文含 ____ 以及 202X年 以及 [待补充]", fontsize=11, fontname="china-ss")
            sp.add_text_annot((80, 120), "内部审阅批注")
            sp.add_stamp_annot(fitz.Rect(300, 300, 420, 380), stamp=0)
            sp2 = sd.new_page(width=595, height=842)
            sp2.insert_text((50, 80), "设备规格 1200x800 尺寸 200x200mm 型号 S205X 均属正常参数", fontsize=11, fontname="china-ss")
            sd.save(str(seal_pdf))
            sd.close()

            chk_p = core_tender_check.run_tender_check(str(seal_pdf), {"export_report": False})
            self.assertEqual(chk_p["status"], "success", chk_p)
            issues_p = chk_p["data"]["issues"]
            # H7: 同一页多种占位符均需报出（不被首个 ____ 吞掉）
            ph_issues = [it for it in issues_p if it["category"] == "未填占位符"]
            ph_details = " ".join(it["detail"] for it in ph_issues)
            self.assertIn("____", ph_details)
            self.assertIn("202X", ph_details)
            self.assertIn("待补充", ph_details)
            # M1: 第 2 页的尺寸/型号中的 x/X 不可误报年份占位符
            self.assertFalse(any("第 2 页" in it["location"] for it in ph_issues))
            # C2: Stamp 记为「提示」而非高危/预警，且脱敏后仍保留 Stamp、仅删除 Text 批注
            self.assertTrue(any(it["category"] == "未扁平化图章注释" and it["severity"] == "提示" for it in issues_p))
            san_p = core_tender_check.run_tender_sanitize(str(seal_pdf), {"clear_metadata": True, "remove_pdf_annotations": True})
            self.assertEqual(san_p["status"], "success", san_p)
            with fitz.open(san_p["data"]["output_path"]) as spd:
                types_left = [a.type[1] for a in (spd[0].annots() or [])]
                self.assertIn("Stamp", types_left)
                self.assertNotIn("Text", types_left)

            # 2) DOCX 脚注修订/批注清理 + 删除表格行 + trackRevisions + people.xml + 必查词不采信批注 + 不懒建页眉
            raw_dx = Path(td) / "raw_audit.docx"
            dx = Path(td) / "audit.docx"
            d = Document()
            d.add_paragraph("纯正文无页眉")
            tbl = d.add_table(rows=2, cols=1)
            tbl.cell(0, 0).text = "保留行"
            tbl.cell(1, 0).text = "删除行"
            # 标记第 2 行为修订删除行 <w:trPr><w:del .../></w:trPr>
            tr2 = tbl.rows[1]._tr
            tr2.insert(0, parse_xml(f'<w:trPr {nsdecls("w")}><w:del w:id="50" w:author="A"/></w:trPr>'))
            # 开启 trackRevisions
            d.settings.element.append(parse_xml(f'<w:trackRevisions {nsdecls("w")}/>'))
            d.save(str(raw_dx))

            # 注入合规关联的 footnotes.xml（含修订与批注引用）、comments.xml（含必查关键词）和 people.xml
            with zipfile.ZipFile(str(raw_dx), "r") as zin, zipfile.ZipFile(str(dx), "w", zipfile.ZIP_DEFLATED) as zout:
                for it in zin.infolist():
                    data = zin.read(it.filename)
                    if it.filename == "[Content_Types].xml":
                        add_ct = (
                            '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>'
                            '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
                            '<Override PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"/>'
                        ).encode("utf-8")
                        data = data.replace(b"</Types>", add_ct + b"</Types>")
                    elif it.filename == "word/_rels/document.xml.rels":
                        add_rels = (
                            '<Relationship Id="rId901" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'
                            '<Relationship Id="rId902" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>'
                            '<Relationship Id="rId903" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/>'
                        ).encode("utf-8")
                        data = data.replace(b"</Relationships>", add_rels + b"</Relationships>")
                    zout.writestr(it.filename, data)
                zout.writestr(
                    "word/comments.xml",
                    f'<?xml version="1.0" encoding="UTF-8"?><w:comments {nsdecls("w")}><w:comment w:id="1" w:author="审稿"><w:p><w:r><w:t>必查秘密编号999</w:t></w:r></w:p></w:comment></w:comments>',
                )
                zout.writestr(
                    "word/footnotes.xml",
                    f'<?xml version="1.0" encoding="UTF-8"?><w:footnotes {nsdecls("w")}><w:footnote w:id="1"><w:p><w:r><w:t>脚注原文</w:t></w:r><w:del w:id="60" w:author="A"><w:r><w:delText>脚注删词</w:delText></w:r></w:del><w:commentRangeStart w:id="1"/><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p></w:footnote></w:footnotes>',
                )
                zout.writestr(
                    "word/people.xml",
                    '<?xml version="1.0" encoding="UTF-8"?><w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:person w15:author="内部作者"/></w15:people>',
                )

            # 0 项检查 + 0 词应拒绝
            zero_res = core_tender_check.run_tender_check(
                str(dx),
                {
                    "blacklist_terms": "",
                    "required_terms": "",
                    "check_placeholders": False,
                    "check_markup": False,
                    "check_metadata": False,
                    "check_low_res_images": False,
                    "check_blank_pages": False,
                },
            )
            self.assertEqual(zero_res["status"], "error")

            # M2: 必查关键词仅出现在批注中，正文缺失应仍报告「必需信息缺失」
            chk_dx = core_tender_check.run_tender_check(str(dx), {"required_terms": "必查秘密编号999", "export_report": False})
            self.assertEqual(chk_dx["status"], "success", chk_dx)
            self.assertTrue(any(it["category"] == "必需信息缺失" for it in chk_dx["data"]["issues"]))
            self.assertTrue(any("people.xml" in it["detail"] for it in chk_dx["data"]["issues"]))

            san_dx = core_tender_check.run_tender_sanitize(str(dx), {"clear_metadata": True, "accept_revisions": True, "remove_comments": True})
            self.assertEqual(san_dx["status"], "success", san_dx)
            with zipfile.ZipFile(san_dx["data"]["output_path"], "r") as zf:
                names = set(zf.namelist())
                self.assertNotIn("word/people.xml", names)
                self.assertNotIn("word/comments.xml", names)
                # 无页眉文档脱敏后不应凭空新增 header*.xml / footer*.xml
                self.assertFalse(any(n.startswith("word/header") or n.startswith("word/footer") for n in names))
                fn_xml = zf.read("word/footnotes.xml").decode("utf-8")
                self.assertIn("脚注原文", fn_xml)
                self.assertNotIn("脚注删词", fn_xml)
                self.assertNotIn("commentReference", fn_xml)
                doc_xml = zf.read("word/document.xml").decode("utf-8")
                self.assertIn("保留行", doc_xml)
                self.assertNotIn("删除行", doc_xml)
                set_xml = zf.read("word/settings.xml").decode("utf-8")
                self.assertNotIn("trackRevisions", set_xml)

            # H8: _make_snippet 保留多行文本上下文
            snip = core_tender_check._make_snippet("第一行\n\n\n目标命中词\n\n尾行", 6, 11, radius=4)
            self.assertIn("目标命中词", snip)

            # 3) Word 排版规整审计回归：保护 wp:anchor / wpg:wgp、嵌套表、trPr 顺序、页眉旧表格清理与空页眉+无页码校验
            wfmt_src = Path(td) / "wfmt_audit.docx"
            wd = Document()
            # 预埋页眉表格，统一页眉时必须连表一并清空
            wd.sections[0].header.add_table(rows=1, cols=1, width=Inches(3.0))
            wd.add_heading("第一章 概述", level=1)
            # 含 tblPrEx 与 cantSplit w:val="0" 的表格 + 嵌套子表
            outer_tbl = wd.add_table(rows=2, cols=2)
            outer_tbl.rows[0]._tr.insert(0, parse_xml(f'<w:tblPrEx {nsdecls("w")}/>'))
            outer_tbl.rows[0]._tr.append(parse_xml(f'<w:trPr {nsdecls("w")}><w:cantSplit w:val="0"/></w:trPr>'))
            nested = outer_tbl.cell(1, 1).add_table(rows=1, cols=1)
            nested.cell(0, 0).text = "子表单元格"
            # 悬浮 wp:anchor 背景图（不得被行内图缩放误改）
            p_anc = wd.add_paragraph()
            p_anc._element.append(
                parse_xml(
                    f'<w:r {nsdecls("w")}><w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
                    f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                    f'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                    f'<wp:anchor><wp:extent cx="9000000" cy="12000000"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                    f'<pic:pic><pic:spPr><a:xfrm><a:ext cx="9000000" cy="12000000"/></a:xfrm></pic:spPr></pic:pic>'
                    f'</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
                )
            )
            wd.save(str(wfmt_src))

            # A3-M4: 开启页眉/页码统一但页眉为空且页码 none 应报错
            bad_hf = core_word_format.run_word_format(
                str(wfmt_src),
                {
                    "headings": {str(i): {"enabled": False} for i in range(1, 7)},
                    "header_footer": {"enabled": True, "header_text": "", "page_number_format": "none"},
                },
            )
            self.assertEqual(bad_hf["status"], "error")

            ok_wf = core_word_format.run_word_format(
                str(wfmt_src),
                {
                    "preset": "tender",
                    "tables": {"enabled": True, "repeat_header": True, "prevent_row_split": True, "autofit_width": True},
                    "images": {"enabled": True, "max_width_pct": 50, "scale_mode": "fit_width", "center_align": True},
                    "header_footer": {"enabled": True, "header_text": "新版统一页眉", "page_number_format": "x_of_y", "skip_first_page": False},
                },
            )
            self.assertEqual(ok_wf["status"], "success", ok_wf)
            out_wd = Document(ok_wf["data"]["output_path"])
            # 页眉旧表格已清空
            self.assertEqual(len(out_wd.sections[0].header.tables), 0)
            self.assertIn("新版统一页眉", out_wd.sections[0].header.paragraphs[0].text)
            # wp:anchor 尺寸未被改写
            anc_ext = out_wd.element.body.xpath(".//*[local-name()='anchor']/*[local-name()='extent']")[0]
            self.assertEqual(anc_ext.get("cx"), "9000000")
            # trPr 位于 tblPrEx 之后，且 cantSplit 无 val="0"
            tr0_children = [ch.tag.split("}")[-1] for ch in out_wd.tables[0].rows[0]._tr]
            self.assertLess(tr0_children.index("tblPrEx"), tr0_children.index("trPr"))
            cs_el = out_wd.tables[0].rows[0]._tr.find(qn("w:trPr")).find(qn("w:cantSplit"))
            self.assertIsNotNone(cs_el)
            self.assertIsNone(cs_el.get(qn("w:val")))
            # settings.xml 含 updateFields=true
            self.assertIsNotNone(out_wd.settings.element.find(qn("w:updateFields")))

    def test_audit_regressions_compress_split_diff_merge_pipeline_packaging(self):
        with tempfile.TemporaryDirectory() as td:
            # 1) core_compress: 1-bit SMask / /Decode [1 0] / /Mask 绝不误判为全不透明
            sm_pdf = Path(td) / "mask_test.pdf"
            rgba = Image.new("RGBA", (64, 64), (20, 80, 180, 0))
            ImageDraw.Draw(rgba).ellipse((10, 10, 54, 54), fill=(20, 80, 180, 255))
            rbuf = io.BytesIO()
            rgba.save(rbuf, format="PNG")
            md = fitz.open()
            mp = md.new_page(width=200, height=200)
            mp.insert_image(fitz.Rect(20, 20, 180, 180), stream=rbuf.getvalue())
            md.save(str(sm_pdf))
            md.close()
            with fitz.open(str(sm_pdf)) as md_chk:
                img_item = md_chk[0].get_images(full=True)[0]
                self.assertFalse(core_compress._is_opaque_smask(md_chk, img_item[1]))

            # ZIP_STORED 条目经 _write_docx_zip_entry 强制转为 ZIP_DEFLATED
            zpath = Path(td) / "stored.zip"
            with zipfile.ZipFile(str(zpath), "w", compression=zipfile.ZIP_DEFLATED) as zout:
                stored_info = zipfile.ZipInfo("word/document.xml")
                stored_info.compress_type = zipfile.ZIP_STORED
                core_compress._write_docx_zip_entry(zout, stored_info, b"<w:document/>" * 50)
            with zipfile.ZipFile(str(zpath), "r") as zin:
                self.assertEqual(zin.getinfo("word/document.xml").compress_type, zipfile.ZIP_DEFLATED)

            # 2) core_split: 同级兄弟子书签切片后保持平级（不塌成 1->2 阶梯）
            toc_pdf = Path(td) / "toc_sibling.pdf"
            tdoc = fitz.open()
            for i in range(4):
                tdoc.new_page().insert_text((40, 60), f"P{i + 1}")
            tdoc.set_toc([[1, "总章", 1], [2, "节A", 2], [2, "节B", 3], [3, "小节B1", 4]])
            tdoc.save(str(toc_pdf))
            tdoc.close()
            with fitz.open(str(toc_pdf)) as sdoc:
                sliced = core_split._slice_toc_for_range(sdoc.get_toc(simple=False), 2, 4)
            self.assertEqual([(row[0], row[1], row[2]) for row in sliced], [(1, "节A", 1), (1, "节B", 2), (2, "小节B1", 3)])

            # 3) core_diff: PDF 首页插封面不引发全文错位；未启用首页不同页眉时忽略隐藏 first_page_header
            p_old, p_new = Path(td) / "old.pdf", Path(td) / "new.pdf"
            for pf, pages_txt in (
                (p_old, ["正文第一页内容", "正文第二页内容", "正文第三页内容"]),
                (p_new, ["新增封面页", "正文第一页内容", "正文第二页内容", "正文第三页内容"]),
            ):
                d = fitz.open()
                for t in pages_txt:
                    d.new_page().insert_text((50, 80), t, fontname="china-ss")
                d.save(str(pf))
                d.close()
            rd_pdf = core_diff.run_diff(str(p_old), str(p_new), True)
            self.assertEqual(rd_pdf["status"], "success", rd_pdf)
            self.assertIn("1 处差异", rd_pdf["msg"])

            h1, h2 = Path(td) / "hd1.docx", Path(td) / "hd2.docx"
            for hf, hidden_txt in ((h1, "隐藏草稿A"), (h2, "隐藏草稿B")):
                dw = Document()
                dw.sections[0].different_first_page_header_footer = False
                dw.sections[0].first_page_header.paragraphs[0].text = hidden_txt
                dw.add_paragraph("相同内容")
                dw.save(str(hf))
            rd_hid = core_diff.run_diff(str(h1), str(h2), True)
            self.assertEqual(rd_hid["status"], "success", rd_hid)
            self.assertIn("0 处差异", rd_hid["msg"])

            # 4) core_pdf_merge: 跳级源 TOC（模拟第三方 PDF 非规范大纲层级）保持兄弟平级，不构造 2->3 阶梯
            pm1, pm2 = Path(td) / "pm1.pdf", Path(td) / "pm2.pdf"
            for pf in (pm1, pm2):
                d = fitz.open()
                d.new_page().insert_text((40, 60), "A")
                d.new_page().insert_text((40, 60), "B")
                d.save(str(pf))
                d.close()
            orig_get_toc = fitz.Document.get_toc

            def _fake_skipped_toc(self_doc, simple=True):
                if Path(str(getattr(self_doc, "name", "") or "")).name == "pm1.pdf":
                    return [
                        [1, "根", 1, {"kind": fitz.LINK_GOTO}],
                        [3, "跳级A", 1, {"kind": fitz.LINK_GOTO}],
                        [3, "跳级B", 2, {"kind": fitz.LINK_GOTO}],
                    ]
                return orig_get_toc(self_doc, simple=simple)

            with patch.object(fitz.Document, "get_toc", _fake_skipped_toc):
                rm_toc = core_pdf_merge.run_pdf_merge([str(pm1), str(pm2)], "toc_flat.pdf", True, 0)
            self.assertEqual(rm_toc["status"], "success", rm_toc)
            with fitz.open(rm_toc["data"]["output_path"]) as mout:
                toc_map = {t[1]: t[0] for t in mout.get_toc()}
                self.assertEqual(toc_map["跳级A"], toc_map["跳级B"])

            # 5) core_pdf_watermark: skip_pages 覆盖全页时拒绝输出无变更副本
            r_skip_all = core_pdf_watermark.run_pdf_watermark(
                str(pm2), mode="text", text="测试", skip_pages=5, skip_watermark_on_skipped=True, add_page_num=True
            )
            self.assertEqual(r_skip_all["status"], "error")

            # 6) core_pipeline: 显式空 wm_text 不可回退「内部资料」，前置校验拦截；未转换 .doc 进入 sanitize 被拦截
            r_bad_wm = core_pipeline.run_pipeline(
                [str(pm2)],
                ["watermark"],
                {"wm_mode": "text", "wm_text": "", "wm_add_page_num": False},
            )
            self.assertEqual(r_bad_wm["status"], "error")

            fake_doc = Path(td) / "legacy.doc"
            fake_doc.write_bytes(b"\xd0\xcf\x11\xe0")
            r_bad_doc = core_pipeline.run_pipeline([str(fake_doc)], ["sanitize"])
            self.assertEqual(r_bad_doc["status"], "error")
            self.assertIn(".doc", r_bad_doc["msg"])

            # 7) 打包与 API 契约校验
            import app_api
            import build_modern

            self.assertEqual(build_modern.APP_VERSION, "2.6.1")
            self.assertEqual(app_api.APP_VERSION, "2.6.1")
            self.assertIn("run_tender_check", app_api.LAZY_MODULE_MAP)
            self.assertIn("run_tender_sanitize", app_api.LAZY_MODULE_MAP)
            build_src = Path(build_modern.__file__).read_text(encoding="utf-8")
            self.assertIn("core_tender_check", build_src)
            self.assertIn("com_office", build_src)

    def test_v261_system_font_enumeration_and_dropdown_ui_contract(self):
        from concurrent.futures import ThreadPoolExecutor
        import app_api

        # 并发调用底层 GDI 字体枚举不应出现 ctypes argtypes 竞态
        if app_api.sys.platform == "win32":
            with ThreadPoolExecutor(max_workers=8) as ex:
                results = list(ex.map(lambda _: app_api._enumerate_windows_font_families(), range(24)))
            self.assertTrue(all(isinstance(r, list) and len(r) > 0 for r in results))

        # 异常回退不应永久毒化 _system_fonts_cache
        prev_cache = app_api._system_fonts_cache
        try:
            app_api._system_fonts_cache = None
            with patch.object(app_api, "_enumerate_windows_font_families", side_effect=RuntimeError("boom")):
                r_err = app_api.get_system_fonts()
            self.assertEqual(r_err["status"], "success")
            self.assertIsNone(app_api._system_fonts_cache)
        finally:
            app_api._system_fonts_cache = prev_cache

        res = app_api.get_system_fonts()
        self.assertEqual(res["status"], "success", res)
        data = res["data"]
        self.assertIsInstance(data["installed_cn"], list)
        self.assertIsInstance(data["installed_en"], list)
        self.assertIn("宋体", data["common_cn"])
        self.assertIn("黑体", data["common_cn"])
        self.assertIn("Times New Roman", data["common_en"])
        # Windows 环境下应能枚举到系统安装字体且不包含竖排 @ 字体
        if app_api.sys.platform == "win32":
            self.assertGreater(len(data["installed_en"]), 0)
            self.assertFalse(any(f.startswith("@") for f in data["installed_cn"] + data["installed_en"]))

        root_dir = Path(__file__).resolve().parent.parent
        html = (root_dir / "web" / "index.html").read_text(encoding="utf-8")
        # 确认已彻底移除强硬固定模板卡片与旧 datalist，改为真 <select> 字体下拉框与自定义方案栏
        self.assertNotIn("wfmt-preset-grid", html)
        self.assertNotIn('id="wfmt-cn-fonts"', html)
        self.assertIn("v2.6.1", html)
        self.assertNotIn("QUANMODOC WORKBENCH · v2.6.0", html)
        self.assertIn('<select id="wfmt-batch-cn"', html)
        self.assertIn('<select id="wfmt-batch-en"', html)
        self.assertIn('<select id="wfmt-body-cn"', html)
        self.assertIn('<select id="wfmt-tbl-cn"', html)
        self.assertIn('<select id="wfmt-scheme-select"', html)
        self.assertIn('id="wfmt-input-backdrop"', html)


if __name__ == "__main__":
    unittest.main()
