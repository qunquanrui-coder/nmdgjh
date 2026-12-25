# -*- coding: utf-8 -*-

import io
import os
import re
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import cv2
import fitz
import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT_DIR = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

import app_api
import bridge
import build_modern
import core_blank_page
import core_ocr
import core_ocr_extract
import core_pdf_merge
import core_pdf_watermark
import core_pipeline


def _load_test_font(size: int = 34):
    for p in ("C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simhei.ttf", "C:/Windows/Fonts/arial.ttf"):
        if Path(p).is_file():
            try:
                return ImageFont.truetype(p, size)
            except Exception:
                continue
    return ImageFont.load_default()


def _make_text_image(lines, size=(900, 320), blur_radius=0.0, rotate_deg=0.0) -> Image.Image:
    im = Image.new("RGB", size, (255, 255, 255))
    draw = ImageDraw.Draw(im)
    font = _load_test_font(38)
    y = 40
    for ln in lines:
        draw.text((40, y), ln, fill=(15, 15, 15), font=font)
        y += 68
    if blur_radius > 0:
        im = im.filter(ImageFilter.GaussianBlur(radius=blur_radius))
    if abs(rotate_deg) > 0.1:
        im = im.rotate(rotate_deg, expand=False, fillcolor=(255, 255, 255))
    return im


def _make_scanned_pdf(pdf_path: Path, pages_lines, blur_radius=0.0) -> None:
    doc = fitz.open()
    for lines in pages_lines:
        im = _make_text_image(lines, size=(900, 420), blur_radius=blur_radius)
        buf = io.BytesIO()
        im.save(buf, format="JPEG", quality=88)
        page = doc.new_page(width=595, height=300)
        page.insert_image(page.rect, stream=buf.getvalue())
    doc.save(str(pdf_path))
    doc.close()


class V240FeaturesTests(unittest.TestCase):
    def setUp(self):
        bridge.reset_cancel()

    def tearDown(self):
        bridge.reset_cancel()

    # ---------- 1. 跨机器启动修复与打包 ----------
    def test_unblock_local_binaries_strips_zone_identifier(self):
        import main

        if sys.platform != "win32":
            self.skipTest("Zone.Identifier ADS 仅适用于 Windows NTFS")

        with tempfile.TemporaryDirectory() as td:
            dll_path = Path(td) / "Python.Runtime.dll"
            dll_path.write_bytes(b"MZfake")
            ads = f"{dll_path}:Zone.Identifier"
            try:
                with open(ads, "w", encoding="utf-8") as f:
                    f.write("[ZoneTransfer]\nZoneId=3\n")
            except OSError:
                self.skipTest("当前临时目录文件系统不支持 NTFS ADS")

            self.assertTrue(os.path.exists(ads))
            main._unblock_local_binaries([Path(td)])
            self.assertFalse(os.path.exists(ads))

    def test_build_modern_writes_dotnet_config_and_collects_packages(self):
        with tempfile.TemporaryDirectory() as td:
            cfg = build_modern.write_dotnet_runtime_config(Path(td))
            self.assertEqual(cfg.name, f"{build_modern.APP_NAME}.exe.config")
            text = cfg.read_text(encoding="utf-8")
            self.assertIn('<loadFromRemoteSources enabled="true" />', text)

        build_src = (ROOT_DIR / "build_modern.py").read_text(encoding="utf-8")
        for flag in ("--collect-all=pythonnet", "--collect-all=clr_loader", "--collect-all=rapidocr"):
            self.assertIn(flag, build_src)

    # ---------- 2. OCR PP-OCRv5/v6 + 多进程并发 + 纠偏 ----------
    def test_ocr_deskew_corrects_tilted_image_and_maps_boxes(self):
        lines = [
            "泉墨工坊文档处理系统第一行",
            "测试倾斜校正算法第二行 2026",
            "自动识别正负倾斜角度第三行",
            "无损透明文本层逆映射第四行",
        ]
        for tilt in (-6.0, 6.0):
            tilted = _make_text_image(lines, size=(900, 420), rotate_deg=tilt)
            bgr = cv2.cvtColor(np.array(tilted), cv2.COLOR_RGB2BGR)
            deskewed, inv_mat, angle = core_ocr._deskew_bgr_image(bgr)
            self.assertIsNotNone(inv_mat, f"tilt={tilt} should trigger deskew")
            self.assertGreater(abs(angle), 3.0, f"tilt={tilt} detected={angle}")
            self.assertEqual(deskewed.shape[:2], bgr.shape[:2])
            _, _, residual = core_ocr._deskew_bgr_image(deskewed)
            self.assertLess(abs(residual), 1.5, f"tilt={tilt} residual={residual}")

            fake_items = [[[[100.0, 100.0], [300.0, 100.0], [300.0, 140.0], [100.0, 140.0]], "测试", 0.99]]
            mapped = core_ocr._map_boxes_affine(fake_items, inv_mat, (900, 420), (900, 420))
            self.assertEqual(len(mapped), 1)
            self.assertEqual(len(mapped[0][0]), 4)

    def test_ocr_multiprocess_parallel_pdf(self):
        if core_ocr.get_shared_rapidocr_engine(use_cls=False) is None:
            self.skipTest("本地未安装 RapidOCR")
        with tempfile.TemporaryDirectory() as td:
            src_pdf = Path(td) / "scan_4p.pdf"
            pages = [
                [f"泉墨工坊第{i}页测试文本", f"合同编号 HT-2026-00{i}"]
                for i in range(1, 5)
            ]
            _make_scanned_pdf(src_pdf, pages, blur_radius=0.8)

            res = core_ocr.run_ocr(
                str(src_pdf),
                engine="rapidocr",
                enhance_mode="auto",
                dpi=180,
                skip_existing_text=False,
                auto_deskew=False,
                detect_inverted=False,
                parallel=True,
            )
            self.assertEqual(res["status"], "success", res)
            out_pdf = Path(res["data"]["output_path"])
            self.assertTrue(out_pdf.is_file())
            self.assertNotEqual(out_pdf.resolve(), src_pdf.resolve())
            with fitz.open(str(out_pdf)) as doc:
                self.assertEqual(len(doc), 4)
                full_text = "\n".join(doc[i].get_text("text") for i in range(4))
                self.assertIn("泉墨工坊", full_text)
                self.assertIn("HT-2026", full_text)

    # ---------- 3. PDF 合并与整理 ----------
    def test_pdf_merge_bookmarks_rotation_and_safety(self):
        with tempfile.TemporaryDirectory() as td:
            p1 = Path(td) / "第一章.pdf"
            p2 = Path(td) / "第二章.pdf"
            for p, label in ((p1, "Page A"), (p2, "Page B")):
                d = fitz.open()
                pg = d.new_page(width=400, height=600)
                pg.insert_text((40, 80), label)
                d.set_toc([[1, f"子目录-{label}", 1]])
                d.save(str(p))
                d.close()

            res = core_pdf_merge.run_pdf_merge([str(p1), str(p2)], "合并测试.pdf", True, 90)
            self.assertEqual(res["status"], "success", res)
            out_path = Path(res["data"]["output_path"])
            self.assertTrue(out_path.is_file())

            with fitz.open(str(out_path)) as merged:
                self.assertEqual(len(merged), 2)
                self.assertEqual(merged[0].rotation, 90)
                self.assertEqual(merged[1].rotation, 90)
                toc = merged.get_toc()
                titles = [t[1] for t in toc]
                self.assertIn("第一章", titles)
                self.assertIn("第二章", titles)
                self.assertIn("子目录-Page A", titles)

            # 再次执行不覆盖已有结果
            res2 = core_pdf_merge.run_pdf_merge([str(p1), str(p2)], "合并测试.pdf", True, 0)
            self.assertEqual(res2["status"], "success", res2)
            self.assertNotEqual(Path(res2["data"]["output_path"]), out_path)

            # 非法文件名拒绝
            bad = core_pdf_merge.run_pdf_merge([str(p1), str(p2)], "CON.pdf", True, 0)
            self.assertEqual(bad["status"], "error")

    # ---------- 4. PDF 水印与页码装订（含旋转页） ----------
    def test_pdf_watermark_and_page_numbers_on_rotated_pages(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "rotated.pdf"
            doc = fitz.open()
            for rot in (0, 90, 180, 270):
                pg = doc.new_page(width=400, height=600)
                pg.set_rotation(rot)
                pg.insert_text((50, 50), f"ROT {rot}")
            doc.save(str(src))
            doc.close()

            res = core_pdf_watermark.run_pdf_watermark(
                str(src),
                mode="text",
                text="内部审阅",
                opacity=0.25,
                font_size=28,
                angle=35,
                tiled=True,
                add_page_num=True,
                page_num_pos="bottom_center",
                page_num_fmt="第 {n} 页 / 共 {total} 页",
                start_num=1,
                skip_first=True,
            )
            self.assertEqual(res["status"], "success", res)
            out_pdf = Path(res["data"]["output_path"])
            with fitz.open(str(out_pdf)) as out_doc:
                self.assertEqual(len(out_doc), 4)
                # 首页跳过页码，后三页含页码且每页都有水印图像层
                self.assertNotIn("第 1 页", out_doc[0].get_text("text"))
                self.assertIn("第 1 页 / 共 3 页", out_doc[1].get_text("text"))
                self.assertIn("第 3 页 / 共 3 页", out_doc[3].get_text("text"))
                for i in range(4):
                    self.assertGreaterEqual(len(out_doc[i].get_images(full=True)), 1)

            # 图片印章模式
            stamp_png = Path(td) / "stamp.png"
            im = Image.new("RGBA", (120, 120), (220, 30, 30, 180))
            im.save(str(stamp_png))
            res_img = core_pdf_watermark.run_pdf_watermark(
                str(src), mode="image", image_path=str(stamp_png), opacity=0.3, tiled=False
            )
            self.assertEqual(res_img["status"], "success", res_img)

    # ---------- 5. 通用 OCR 文字提取 ----------
    def test_ocr_extract_image_and_pdf_to_txt_md_docx(self):
        if core_ocr.get_shared_rapidocr_engine(use_cls=False) is None:
            self.skipTest("本地未安装 RapidOCR")
        with tempfile.TemporaryDirectory() as td:
            img_path = Path(td) / "notice.png"
            _make_text_image(["泉墨工坊通用文字提取", "支持导出 TXT Markdown Word"]).save(str(img_path))

            for fmt in ("txt", "md", "docx"):
                res = core_ocr_extract.run_ocr_extract(str(img_path), output_format=fmt, enhance_mode="fast")
                self.assertEqual(res["status"], "success", res)
                out_file = Path(res["data"]["output_path"])
                self.assertTrue(out_file.is_file())
                self.assertEqual(out_file.suffix.lower(), f".{fmt}")
                self.assertIn("泉墨工坊", res["data"]["preview_text"])

    # ---------- 6. PDF 缩略图、扫描件检测 & 空白页可视删除 ----------
    def test_thumbnails_inspect_scanned_and_blank_preview_delete(self):
        with tempfile.TemporaryDirectory() as td:
            pdf_path = Path(td) / "mixed.pdf"
            doc = fitz.open()
            p1 = doc.new_page(width=400, height=500)
            p1.insert_text((40, 80), "Cover page with plenty of searchable digital text here.")
            doc.new_page(width=400, height=500)  # blank page 2
            p3 = doc.new_page(width=400, height=500)
            p3.insert_text((40, 80), "Body page three with content.")
            doc.new_page(width=400, height=500)  # blank page 4
            doc.save(str(pdf_path))
            doc.close()

            # 缩略图分页渲染
            th = app_api.render_pdf_thumbnails(str(pdf_path), start_page=2, limit=2, thumb_width=140)
            self.assertEqual(th["status"], "success", th)
            self.assertEqual(th["data"]["total_pages"], 4)
            self.assertEqual([t["page"] for t in th["data"]["thumbnails"]], [2, 3])
            self.assertTrue(th["data"]["thumbnails"][0]["data_url"].startswith("data:image/jpeg;base64,"))

            # 扫描件识别 vs 电子版识别
            meta_digital = app_api.inspect_path(str(pdf_path))
            self.assertFalse(meta_digital["data"]["is_scanned_pdf"])

            scan_pdf = Path(td) / "scanned.pdf"
            _make_scanned_pdf(scan_pdf, [["纯图像扫描页"]])
            meta_scan = app_api.inspect_path(str(scan_pdf))
            self.assertTrue(meta_scan["data"]["is_scanned_pdf"])

            # 空白页预览与精准勾选删除
            prev = core_blank_page.preview_pdf_blank_pages(str(pdf_path), thumb_width=120)
            self.assertEqual(prev["status"], "success", prev)
            cand_pages = [c["page"] for c in prev["data"]["candidates"]]
            self.assertEqual(cand_pages, [2, 4])

            # 拒绝删除全部页面
            deny = core_blank_page.run_rm_blank_selected_pages(str(pdf_path), [1, 2, 3, 4])
            self.assertEqual(deny["status"], "error")

            # 只删第 2 页，保留第 4 页并生成 .blankbak 备份
            del_res = core_blank_page.run_rm_blank_selected_pages(str(pdf_path), [2])
            self.assertEqual(del_res["status"], "success", del_res)
            with fitz.open(str(pdf_path)) as after_doc:
                self.assertEqual(len(after_doc), 3)
            baks = list(Path(td).glob("*.blankbak*"))
            self.assertGreaterEqual(len(baks), 1)

    # ---------- 7. 自动化流水线 ----------
    def test_pipeline_chaining_preserves_originals_and_clean_bookmarks(self):
        with tempfile.TemporaryDirectory() as td:
            f1 = Path(td) / "标的文档A.pdf"
            f2 = Path(td) / "标的文档B.pdf"
            for fp, txt in ((f1, "Document Alpha"), (f2, "Document Beta")):
                d = fitz.open()
                pg = d.new_page(width=400, height=500)
                pg.insert_text((40, 80), txt)
                d.save(str(fp))
                d.close()

            orig_bytes_1 = f1.read_bytes()
            orig_bytes_2 = f2.read_bytes()

            res = core_pipeline.run_pipeline(
                [str(f1), str(f2)],
                ["pdfmerge", "watermark"],
                {"merge_name": "合订成品.pdf", "wm_mode": "pagenum", "wm_add_page_num": True},
            )
            self.assertEqual(res["status"], "success", res)
            out_path = Path(res["data"]["output_path"])
            self.assertTrue(out_path.is_file())
            self.assertEqual(f1.read_bytes(), orig_bytes_1)
            self.assertEqual(f2.read_bytes(), orig_bytes_2)

            with fitz.open(str(out_path)) as final_doc:
                self.assertEqual(len(final_doc), 2)
                toc_titles = [t[1] for t in final_doc.get_toc()]
                self.assertIn("标的文档A", toc_titles)
                self.assertIn("标的文档B", toc_titles)
                self.assertFalse(any(t.startswith("000_") for t in toc_titles))
                self.assertIn("第 1 页 / 共 2 页", final_doc[0].get_text("text"))

    # ---------- 8. 前端 HTML / JS 契约校验 ----------
    def test_frontend_html_handlers_and_views_exist_in_script_js(self):
        html = (ROOT_DIR / "web" / "index.html").read_text(encoding="utf-8")
        js = (ROOT_DIR / "web" / "script.js").read_text(encoding="utf-8")

        # 所有 data-view 都有对应 #view-<id> 与 VIEW_META
        views = set(re.findall(r'data-view="([a-z0-9_]+)"', html))
        self.assertGreaterEqual(len(views), 19)
        for v in views:
            self.assertIn(f'id="view-{v}"', html, f"Missing view container for {v}")
            self.assertRegex(js, rf"\b{v}\s*:", f"Missing VIEW_META/config entry for {v}")

        # 所有 onclick/onchange 调用的函数都在 script.js 定义
        called_fns = set(re.findall(r'on(?:click|change)="[^"]*?\b([A-Za-z_][A-Za-z0-9_]*)\s*\(', html))
        called_fns -= {"if", "return"}
        for fn in sorted(called_fns):
            self.assertRegex(
                js,
                rf"(?:async\s+)?function\s+{re.escape(fn)}\s*\(",
                f"Handler {fn}() referenced in index.html is missing in script.js",
            )

        # 所有 .nav-item 必须有 title（支持侧边栏折叠悬浮提示）
        nav_tags = re.findall(r'<a\s+[^>]*class="nav-item[^"]*"[^>]*>', html)
        self.assertGreaterEqual(len(nav_tags), 19)
        for tag in nav_tags:
            self.assertIn('title="', tag, f"Collapsed sidebar tooltip missing on: {tag}")

        # 确认 loadThumbBatch/previewBlankPdfPages 不再使用 innerHTML 拼接后端报错
        self.assertNotIn("grid.innerHTML = `<div class=\"file-queue-empty\"", js)

    # ---------- 9. Round-1 审计缺陷专项回归 ----------
    def test_watermark_coverage_on_rotated_cropped_and_nonzero_mediabox(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "cropped_rot.pdf"
            doc = fitz.open()
            for rot in (0, 90, 180, 270):
                pg = doc.new_page(width=600, height=800)
                doc.xref_set_key(pg.xref, "MediaBox", "[100 150 700 950]")
                doc.xref_set_key(pg.xref, "CropBox", "[180 250 620 850]")
                pg.set_rotation(rot)
            doc.save(str(src))
            doc.close()

            # 验证 0/90/180/270 旋转 + 非零 MediaBox + 偏移 CropBox 下全页水印 100% 精准覆盖（无 32% 偏移缺口）
            stamp_png = Path(td) / "solid_red.png"
            Image.new("RGBA", (300, 300), (220, 30, 30, 255)).save(str(stamp_png))

            def _full_red_layer(_img_path, _op, _ang, page_w, page_h, _tiled):
                im = Image.new("RGBA", (max(16, int(round(page_w))), max(16, int(round(page_h)))), (220, 30, 30, 140))
                b = io.BytesIO()
                im.save(b, format="PNG")
                return b.getvalue()

            with mock.patch.object(core_pdf_watermark, "_build_image_watermark_png", side_effect=_full_red_layer):
                res = core_pdf_watermark.run_pdf_watermark(
                    str(src), mode="image", image_path=str(stamp_png), opacity=0.5, angle=0, tiled=False
                )
            self.assertEqual(res["status"], "success", res)
            out_pdf = Path(res["data"]["output_path"])
            with fitz.open(str(out_pdf)) as out_doc:
                for i, rot in enumerate((0, 90, 180, 270)):
                    pix = out_doc[i].get_pixmap(dpi=72)
                    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
                    red_ratio = float(((arr[:, :, 0].astype(int) - arr[:, :, 2].astype(int)) > 20).mean())
                    self.assertGreaterEqual(red_ratio, 0.99, f"Watermark coverage={red_ratio:.3f} at rot={rot}")

    def test_watermark_ignores_hidden_params_when_inactive(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "simple.pdf"
            d = fitz.open()
            d.new_page(width=400, height=500)
            d.save(str(src))
            d.close()

            # pagenum 模式不应因隐藏的 opacity/font_size 报错
            r1 = core_pdf_watermark.run_pdf_watermark(
                str(src), mode="pagenum", opacity="bad", font_size="bad", angle="bad", start_num=1
            )
            self.assertEqual(r1["status"], "success", r1)

            # text 模式未勾页码时不应因隐藏的 start_num=0 报错
            r2 = core_pdf_watermark.run_pdf_watermark(
                str(src), mode="text", text="测试", add_page_num=False, start_num=0
            )
            self.assertEqual(r2["status"], "success", r2)

    def test_pdf_merge_toc_hierarchy_jump_and_list_folder_self_exclusion(self):
        with tempfile.TemporaryDirectory() as td:
            p1 = Path(td) / "1.pdf"
            p2 = Path(td) / "2.pdf"
            d1 = fitz.open()
            d1.new_page(width=400, height=500)
            # 无页码的一级书签会被 1 <= pno <= page_cnt 过滤，其二级子书签映射为 lvl=3，旧逻辑直接导致 set_toc 抛 ValueError 丢光全部书签
            d1.set_toc([[1, "无页码分组", -1], [2, "跳级节", 1]])
            d1.save(str(p1))
            d1.close()

            d2 = fitz.open()
            d2.new_page(width=400, height=500)
            d2.save(str(p2))
            d2.close()

            # 以 list 形式传文件夹路径（模拟 UI 传参）
            res1 = core_pdf_merge.run_pdf_merge([td], "合并文档.pdf", True, 0)
            self.assertEqual(res1["status"], "success", res1)
            self.assertEqual(res1["data"]["total_pages"], 2)
            with fitz.open(res1["data"]["output_path"]) as m1:
                titles = [t[1] for t in m1.get_toc()]
                self.assertIn("1", titles)
                self.assertIn("跳级节", titles)
                self.assertIn("2", titles)

            # 第二次重复以 list 传同一文件夹：不得把上次产出的 合并文档.pdf 再次合进去！
            res2 = core_pdf_merge.run_pdf_merge([td], "合并文档.pdf", True, 0)
            self.assertEqual(res2["status"], "success", res2)
            self.assertEqual(res2["data"]["total_pages"], 2)

    def test_ocr_extract_docx_sanitizes_xml_control_chars(self):
        with tempfile.TemporaryDirectory() as td:
            img_path = Path(td) / "ctrl.png"
            _make_text_image(["TEST"]).save(str(img_path))

            class _FakeEngine:
                backend_label = "FakeOCR"

                def __call__(self, _bgr):
                    return [[[[10, 10], [100, 10], [100, 40], [10, 40]], "正常\x00文字\x0c包含\x1f控制符", 0.98]], 0.01

            with mock.patch.object(core_ocr, "get_shared_rapidocr_engine", return_value=_FakeEngine()):
                res = core_ocr_extract.run_ocr_extract(str(img_path), output_format="docx", enhance_mode="fast")
            self.assertEqual(res["status"], "success", res)
            self.assertTrue(Path(res["data"]["output_path"]).is_file())

    def test_pipeline_exact_merge_name_dotted_name_and_mixed_inputs(self):
        with tempfile.TemporaryDirectory() as td:
            f1 = Path(td) / "标书一.pdf"
            f2 = Path(td) / "标书二.pdf"
            extra_docx = Path(td) / "附表.docx"
            from docx import Document
            doc_w = Document()
            doc_w.add_paragraph("附表内容")
            doc_w.save(str(extra_docx))
            for fp, txt in ((f1, "One"), (f2, "Two")):
                d = fitz.open()
                pg = d.new_page(width=400, height=500)
                pg.insert_text((40, 80), txt)
                d.save(str(fp))
                d.close()

            # 1) pdfclean -> pdfmerge，检查书签不含 _去边，且含小数点的 merge_name 不被截断也不拼接 _流水线产出
            res = core_pipeline.run_pipeline(
                [str(f1), str(f2)],
                ["pdfclean", "pdfmerge"],
                {"merge_name": "2026.04合订"},
            )
            self.assertEqual(res["status"], "success", res)
            out_path = Path(res["data"]["output_path"])
            self.assertEqual(out_path.name, "2026.04合订.pdf")
            with fitz.open(str(out_path)) as merged:
                titles = [t[1] for t in merged.get_toc()]
                self.assertEqual(titles, ["标书一", "标书二"])

            # 2) 混入非 PDF 文件执行 pdfmerge，非 PDF 不得静默丢失
            res_mix = core_pipeline.run_pipeline(
                [str(f1), str(f2), str(extra_docx)],
                ["pdfmerge"],
                {"merge_name": "混合合订.pdf"},
            )
            self.assertEqual(res_mix["status"], "success", res_mix)
            out_dir = Path(res_mix["data"]["output_path"])
            self.assertTrue(out_dir.is_dir())
            out_names = {p.name for p in out_dir.iterdir()}
            self.assertIn("混合合订.pdf", out_names)
            self.assertIn("附表.docx", out_names)

    def test_cancel_does_not_permanently_break_preview_pdf_blank_pages(self):
        with tempfile.TemporaryDirectory() as td:
            pdf_path = Path(td) / "p.pdf"
            d = fitz.open()
            d.new_page(width=300, height=400).insert_text((30, 50), "Hello")
            d.new_page(width=300, height=400)
            d.save(str(pdf_path))
            d.close()

            api = app_api.AppApi()
            app_api.cancel_current_task()
            self.assertTrue(bridge.is_cancelled())
            res = api.invoke("preview_pdf_blank_pages", [str(pdf_path), 120])
            self.assertEqual(res["status"], "success", res)
            self.assertEqual([c["page"] for c in res["data"]["candidates"]], [2])

    def test_render_pdf_thumbnails_clamps_start_page_and_ask_files_error_returns_list(self):
        with tempfile.TemporaryDirectory() as td:
            pdf_path = Path(td) / "short.pdf"
            d = fitz.open()
            for i in range(3):
                d.new_page(width=300, height=400).insert_text((30, 50), f"P{i + 1}")
            d.save(str(pdf_path))
            d.close()

            th = app_api.render_pdf_thumbnails(str(pdf_path), start_page=50, limit=10)
            self.assertEqual(th["status"], "success", th)
            self.assertEqual(th["data"]["start_page"], 3)
            self.assertEqual([t["page"] for t in th["data"]["thumbnails"]], [3])

        def _boom():
            raise RuntimeError("dialog error")

        self.assertEqual(app_api.AppApi._run_raw_function("ask_files", _boom), [])
        self.assertEqual(app_api.AppApi._run_raw_function("ask_file", _boom), "")

    def test_main_freeze_support_order_and_build_prerelease_version(self):
        main_src = (ROOT_DIR / "main.py").read_text(encoding="utf-8")
        # 顶层不得存在未受 if __name__ == "__main__" 保护的 _unblock_local_binaries() / setup_logging() / import webview
        top_before_main = main_src.split('if __name__ == "__main__":')[0]
        self.assertNotIn("\n_unblock_local_binaries()", top_before_main)
        self.assertNotIn("\nsetup_logging()", top_before_main)
        self.assertNotIn("\nimport webview", top_before_main)

        self.assertEqual(build_modern.normalize_version("v2.4.0-rc1"), (2, 4, 0, 0))
        self.assertEqual(build_modern.format_version_tuple(build_modern.normalize_version("v2.4.0-rc1")), "2.4.0")
        self.assertEqual(build_modern.format_version_tuple(build_modern.normalize_version("v2.4")), "2.4.0")

    def test_blank_page_rejects_bool_and_cleans_orphan_backup(self):
        with tempfile.TemporaryDirectory() as td:
            pdf_path = Path(td) / "locked.pdf"
            d = fitz.open()
            d.new_page(width=300, height=400).insert_text((30, 50), "Keep")
            d.new_page(width=300, height=400)
            d.save(str(pdf_path))
            d.close()

            bad = core_blank_page.run_rm_blank_selected_pages(str(pdf_path), [True])
            self.assertEqual(bad["status"], "error")

            with mock.patch.object(core_blank_page.os, "replace", side_effect=PermissionError("locked")):
                fail = core_blank_page.run_rm_blank_selected_pages(str(pdf_path), [2])
            self.assertEqual(fail["status"], "error")
            self.assertEqual(list(Path(td).glob("*.blankbak*")), [])

    # ---------- 10. Round-2 审计缺陷专项回归 ----------
    def test_pipeline_folder_rerun_with_pdfmerge_does_not_self_ingest(self):
        with tempfile.TemporaryDirectory() as td:
            for name in ("1.pdf", "2.pdf"):
                d = fitz.open()
                d.new_page(width=300, height=400).insert_text((30, 50), name)
                d.save(str(Path(td) / name))
                d.close()

            r1 = core_pipeline.run_pipeline(td, ["pdfmerge"], {"merge_name": "流水线合并.pdf"})
            self.assertEqual(r1["status"], "success", r1)
            with fitz.open(r1["data"]["output_path"]) as doc1:
                self.assertEqual(len(doc1), 2)

            # 第二次重复执行不得吃进上次产出的 流水线合并.pdf
            r2 = core_pipeline.run_pipeline(td, ["pdfmerge"], {"merge_name": "流水线合并.pdf"})
            self.assertEqual(r2["status"], "success", r2)
            with fitz.open(r2["data"]["output_path"]) as doc2:
                self.assertEqual(len(doc2), 2)

            # 空字符串选项不应在非激活模式下抛 raw ValueError
            r3 = core_pipeline.run_pipeline(
                str(Path(td) / "1.pdf"), ["watermark"], {"wm_mode": "pagenum", "wm_angle": ""}
            )
            self.assertEqual(r3["status"], "success", r3)

    def test_watermark_rejects_inf_and_bool_params_cleanly(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "p.pdf"
            d = fitz.open()
            d.new_page(width=300, height=400)
            d.save(str(src))
            d.close()

            r_inf = core_pdf_watermark.run_pdf_watermark(str(src), mode="text", text="测试", font_size=float("inf"))
            self.assertEqual(r_inf["status"], "error")
            self.assertIn("格式无效", r_inf["msg"])

            r_bool = core_pdf_watermark.run_pdf_watermark(str(src), mode="pagenum", start_num=True)
            self.assertEqual(r_bool["status"], "error")

    def test_invoice_180_inverted_ocr_retry_and_progress_reaches_100(self):
        if core_ocr.get_shared_rapidocr_engine(use_cls=True) is None:
            self.skipTest("本地未安装 RapidOCR cls 模型")
        import core_invoice

        inv_im = _make_text_image(
            [
                "增值税电子普通发票",
                "发票代码: 011002100711",
                "发票号码: 98765432",
                "开票日期: 2026年04月15日",
                "金额 1000.00 税率 13% 税额 130.00 价税合计 1130.00",
            ],
            size=(1100, 460),
        ).rotate(180)
        bgr_180 = cv2.cvtColor(np.array(inv_im), cv2.COLOR_RGB2BGR)
        text = core_invoice._ocr_bgr_array(bgr_180)
        info = core_invoice.get_info_strict_code(text)
        self.assertEqual(info[1], "98765432", f"Expected inverted invoice number parsed, got text={text!r}, info={info}")

        # 校验最后一张发票识别失败时进度条依然到达 100% (2/2)
        with tempfile.TemporaryDirectory() as td:
            p1 = Path(td) / "1_ok.pdf"
            p2 = Path(td) / "2_blank.pdf"
            d1 = fitz.open()
            d1.new_page(width=400, height=400).insert_text((20, 40), "发票代码 011002100711 发票号码 12345678 开票日期 2026年01月01日 价税合计 100.00")
            d1.save(str(p1))
            d1.close()
            d2 = fitz.open()
            d2.new_page(width=400, height=400)
            d2.save(str(p2))
            d2.close()

            calls = []
            with mock.patch.object(bridge, "update_progress", side_effect=lambda c, t, m="": calls.append((c, t))):
                core_invoice.run_invoice(td, False)
            self.assertIn((2, 2), calls, f"Progress never reached 2/2: {calls}")

    def test_ci_workflow_dependency_check_does_not_use_missing_rapidocr_version_attr(self):
        wf = (ROOT_DIR / ".github" / "workflows" / "build.yml").read_text(encoding="utf-8")
        self.assertNotIn("rapidocr.__version__", wf)
        self.assertIn("importlib.metadata.version('rapidocr')", wf)
        self.assertIn("$PSNativeCommandUseErrorActionPreference = $true", wf)


if __name__ == "__main__":
    unittest.main()
