# -*- coding: utf-8 -*-

import io
import os
import re
import shutil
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

    # ---------- 11. v2.4.1 专项回归（文件过滤器、WebView2 拖拽直连、流水线转图/合PDF） ----------
    def test_all_webview_file_filters_pass_pywebview_parse_file_type(self):
        from webview.util import parse_file_type

        self.assertGreaterEqual(len(app_api._FILE_FILTERS), 8)
        for name, spec in app_api._FILE_FILTERS.items():
            for ft in spec["webview"]:
                desc, exts = parse_file_type(ft)
                self.assertTrue(desc, f"Filter {name!r} empty description for {ft!r}")
                self.assertTrue(exts, f"Filter {name!r} empty extensions for {ft!r}")

    def test_ask_files_and_ask_file_retry_without_filter_on_value_error(self):
        calls = []

        class _FakeWindow:
            def create_file_dialog(self, mode, **kwargs):
                calls.append(dict(kwargs))
                if "file_types" in kwargs:
                    raise ValueError("bad filter")
                return ("C:/fake/doc1.docx", "C:/fake/doc2.pdf")

        with mock.patch.object(bridge, "get_window", return_value=_FakeWindow()), \
             mock.patch.object(app_api, "_remember_path_dir"):
            files = app_api.ask_files("pipeline")
            self.assertEqual(files, ["C:/fake/doc1.docx", "C:/fake/doc2.pdf"])
            self.assertEqual(len(calls), 2)
            self.assertIn("file_types", calls[0])
            self.assertNotIn("file_types", calls[1])

            calls.clear()
            single = app_api.ask_file("word_pdf")
            self.assertEqual(single, "C:/fake/doc1.docx")
            self.assertEqual(len(calls), 2)

    def test_webview2_direct_drop_hook_handles_files_folders_and_percent_names(self):
        import threading
        import main
        from webview.platforms import edgechromium

        received = []
        done = threading.Event()

        class _FakeBridge:
            def call_frontend(self, fn, *args):
                received.append((fn, args))
                done.set()

        class _FakeAppApi:
            def _remember_path_dir(self, _p):
                pass

        class _FakeObj:
            def __init__(self, path):
                self.Path = path

        class _FakeArgs:
            def __init__(self, msg_json, objs):
                self._msg = msg_json
                self._objs = objs

            def get_WebMessageAsJson(self):
                return self._msg

            def get_AdditionalObjects(self):
                return self._objs

        orig_notify = edgechromium.EdgeChrome.on_script_notify
        orig_patched = getattr(edgechromium.EdgeChrome, "_quanmo_drop_patched", False)
        try:
            edgechromium.EdgeChrome._quanmo_drop_patched = False
            ok = main._install_webview2_drop_hook(_FakeBridge(), _FakeAppApi())
            self.assertTrue(ok)

            # 同时包含含 % 的文件路径 + 文件夹路径
            args = _FakeArgs(
                '"QuanMoDrop"',
                [_FakeObj(r"D:\资料\标书%20最终版.docx"), _FakeObj(r"D:\资料\2026.05扫描文件夹")],
            )
            edgechromium.EdgeChrome.on_script_notify(None, None, args)
            self.assertTrue(done.wait(timeout=2.0))
            self.assertEqual(received[0][0], "handle_dropped_paths")
            self.assertEqual(
                received[0][1][0],
                [r"D:\资料\标书%20最终版.docx", r"D:\资料\2026.05扫描文件夹"],
            )

            # 空对象列表应通知 handle_drop_empty 而非静默吞掉
            received.clear()
            done.clear()
            edgechromium.EdgeChrome.on_script_notify(None, None, _FakeArgs('"QuanMoDrop"', []))
            self.assertTrue(done.wait(timeout=2.0))
            self.assertEqual(received[0][0], "handle_drop_empty")
        finally:
            edgechromium.EdgeChrome.on_script_notify = orig_notify
            edgechromium.EdgeChrome._quanmo_drop_patched = orig_patched

    def test_pipeline_pdf2img_img2pdf_ocr_compress_and_loose_images(self):
        with tempfile.TemporaryDirectory() as td:
            # 1) PDF -> pdf2img -> img2pdf -> compress（模拟 Word 固化归档流后半段，不依赖 Office COM）
            src_pdf = Path(td) / "标书正文.pdf"
            _make_scanned_pdf(src_pdf, [["泉墨工坊固化测试第一页"], ["泉墨工坊固化测试第二页"]])
            orig_bytes = src_pdf.read_bytes()

            steps = ["pdf2img", "img2pdf", "compress"]
            if core_ocr.get_shared_rapidocr_engine(use_cls=False) is not None:
                steps = ["pdf2img", "img2pdf", "ocr", "compress"]

            res = core_pipeline.run_pipeline(
                str(src_pdf),
                steps,
                {"p2i_edge": 1200, "p2i_quality": 88, "comp_size": 20, "comp_unit": "MB", "ocr_enhance": "fast"},
            )
            self.assertEqual(res["status"], "success", res)
            out_pdf = Path(res["data"]["output_path"])
            self.assertTrue(out_pdf.is_file())
            self.assertEqual(out_pdf.name, "标书正文_流水线产出.pdf")
            self.assertEqual(src_pdf.read_bytes(), orig_bytes)
            with fitz.open(str(out_pdf)) as doc:
                self.assertEqual(len(doc), 2)
                self.assertGreaterEqual(len(doc[0].get_images(full=True)), 1)
                if "ocr" in steps:
                    txt = doc[0].get_text("text") + doc[1].get_text("text")
                    self.assertIn("泉墨工坊", txt)

            # 2) 仅 pdf2img（目录输出发布）
            res_imgs = core_pipeline.run_pipeline(str(src_pdf), ["pdf2img"], {"p2i_edge": 800, "p2i_quality": 85})
            self.assertEqual(res_imgs["status"], "success", res_imgs)
            out_dir = Path(res_imgs["data"]["output_path"])
            self.assertTrue(out_dir.is_dir())
            self.assertEqual(len(list(out_dir.glob("*.jpg"))), 2)

            # 3) pdf2img 后漏选 img2pdf 直接接 ocr 应给出清晰提示
            res_bad = core_pipeline.run_pipeline(str(src_pdf), ["pdf2img", "ocr"], {"p2i_edge": 600, "p2i_quality": 80})
            self.assertEqual(res_bad["status"], "error")
            self.assertIn("图片合成 PDF", res_bad["msg"])

            # 4) 零散图片列表直接走 img2pdf
            img_dir = Path(td) / "扫描图集"
            img_dir.mkdir()
            img1 = img_dir / "1.png"
            img2 = img_dir / "2.png"
            _make_text_image(["图片页一"]).save(str(img1))
            _make_text_image(["图片页二"]).save(str(img2))
            res_loose = core_pipeline.run_pipeline([str(img1), str(img2)], ["img2pdf"])
            self.assertEqual(res_loose["status"], "success", res_loose)
            loose_pdf = Path(res_loose["data"]["output_path"])
            self.assertTrue(loose_pdf.is_file())
            with fitz.open(str(loose_pdf)) as ldoc:
                self.assertEqual(len(ldoc), 2)

    def test_pipeline_progress_monotonic_and_loose_image_order_and_naming(self):
        with tempfile.TemporaryDirectory() as td:
            # 1) 混排队列 ["封面.png", "正文.pdf", "封底.png"] 走 img2pdf -> pdfmerge 应保持原始顺序且单图按原名命名
            cover = Path(td) / "封面.png"
            back = Path(td) / "封底.png"
            body = Path(td) / "正文.pdf"
            Image.new("RGB", (200, 300), "white").save(str(cover))
            Image.new("RGB", (200, 300), "white").save(str(back))
            d = fitz.open()
            d.new_page(width=300, height=400).insert_text((30, 50), "body")
            d.save(str(body))
            d.close()

            emitted = []
            with mock.patch.object(
                bridge,
                "call_frontend",
                side_effect=lambda fn, *args: emitted.append(args) if fn == "update_progress" else None,
            ):
                res = core_pipeline.run_pipeline(
                    [str(cover), str(body), str(back)],
                    ["img2pdf", "pdfmerge"],
                    {"merge_name": "装订本.pdf"},
                )
            self.assertEqual(res["status"], "success", res)
            merged = Path(res["data"]["output_path"])
            with fitz.open(str(merged)) as mdoc:
                self.assertEqual(len(mdoc), 3)
                toc_titles = [row[1] for row in mdoc.get_toc()]
                self.assertEqual(toc_titles, ["封面", "正文", "封底"])

            # 进度应单调递增且全部 total > 0
            self.assertGreater(len(emitted), 0)
            ratios = []
            for cur, tot, _msg in emitted:
                self.assertGreater(tot, 0)
                ratios.append(cur / tot)
            self.assertEqual(ratios, sorted(ratios), f"Non-monotonic pipeline progress: {ratios}")

            # 2) 连续多张松散图显式顺序 ["封面.png", "01正文.png"] 不得被自然排序反超
            wide_img = Path(td) / "封面图.png"
            tall_img = Path(td) / "01正文图.png"
            Image.new("RGB", (400, 200), "white").save(str(wide_img))
            Image.new("RGB", (200, 400), "white").save(str(tall_img))
            r_ord = core_pipeline.run_pipeline([str(wide_img), str(tall_img)], ["img2pdf"])
            self.assertEqual(r_ord["status"], "success", r_ord)
            with fitz.open(r_ord["data"]["output_path"]) as odoc:
                self.assertEqual(len(odoc), 2)
                self.assertGreater(odoc[0].rect.width, odoc[0].rect.height)
                self.assertGreater(odoc[1].rect.height, odoc[1].rect.width)

    def test_pipeline_audit_edge_cases_merge_to_img_noop_blankbak_and_empty_dir(self):
        with tempfile.TemporaryDirectory() as td:
            p1 = Path(td) / "1.pdf"
            p2 = Path(td) / "2.pdf"
            for p in (p1, p2):
                d = fitz.open()
                d.new_page(width=200, height=200).insert_text((20, 40), p.stem)
                d.save(str(p))
                d.close()

            # 1) pdfmerge -> pdf2img 不得创建名为 "合订本.pdf" 的目录
            r_mi = core_pipeline.run_pipeline(
                [str(p1), str(p2)],
                ["pdfmerge", "pdf2img"],
                {"merge_name": "合订本.pdf", "p2i_edge": 400, "p2i_quality": 80},
            )
            self.assertEqual(r_mi["status"], "success", r_mi)
            out_dir = Path(r_mi["data"]["output_path"])
            self.assertTrue(out_dir.is_dir())
            self.assertFalse(out_dir.name.lower().endswith(".pdf"), f"Directory should not end with .pdf: {out_dir}")
            self.assertEqual(len(list(out_dir.glob("*.jpg"))), 2)

            # 2) 无任何实际生效步骤的空跑流水线应返回 error，而非静默复制原文件
            r_noop1 = core_pipeline.run_pipeline(str(p1), ["word2pdf"])
            self.assertEqual(r_noop1["status"], "error")
            r_noop2 = core_pipeline.run_pipeline(str(p1), ["pdfmerge"])
            self.assertEqual(r_noop2["status"], "error")

            # 3) 尾部空目录不得覆盖 out_parent，且扫描文件夹时跳过 .blankbak 备份
            empty_dir = Path(td) / "empty_sub"
            empty_dir.mkdir()
            bak_file = Path(td) / "1.blankbak.pdf"
            shutil.copy2(p1, bak_file)
            files_a, out_p_a = core_pipeline._collect_pipeline_inputs([str(p1), str(empty_dir)])
            self.assertEqual(out_p_a, Path(td).resolve())
            files_b, _ = core_pipeline._collect_pipeline_inputs(td)
            self.assertFalse(any(".blankbak" in f.name for f in files_b))

    def test_numeric_unit_and_window_drop_audit_fixes(self):
        import threading
        import core_pdf2img
        import core_compress
        import main

        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "sample.pdf"
            d = fitz.open()
            d.new_page(width=200, height=200)
            d.save(str(src))
            d.close()

            # pdf2img 拒绝 bool / inf / 非整数浮点
            self.assertEqual(core_pdf2img.run_pdf2img(str(src), True, 90)["status"], "error")
            self.assertEqual(core_pdf2img.run_pdf2img(str(src), float("inf"), 90)["status"], "error")
            self.assertEqual(core_pdf2img.run_pdf2img(str(src), 1024.5, 90)["status"], "error")

            # compress 拒绝 bool / 非法单位 / 溢出
            self.assertEqual(core_compress.run_compress(str(src), True, "MB")["status"], "error")
            self.assertEqual(core_compress.run_compress(str(src), 5, "GB")["status"], "error")
            self.assertEqual(core_compress.run_compress(str(src), 1e308, "MB")["status"], "error")

            # pdf_merge 拒绝 bool / inf / 非整数浮点
            self.assertEqual(core_pdf_merge.run_pdf_merge([str(src)], "m.pdf", True, False)["status"], "error")
            self.assertEqual(core_pdf_merge.run_pdf_merge([str(src)], "m.pdf", True, float("inf"))["status"], "error")
            self.assertEqual(core_pdf_merge.run_pdf_merge([str(src)], "m.pdf", True, 90.5)["status"], "error")

            # _opt_bool 正确解析 None / "false" / "0"
            self.assertTrue(core_pipeline._opt_bool({"k": None}, "k", True))
            self.assertFalse(core_pipeline._opt_bool({"k": "false"}, "k", True))
            self.assertFalse(core_pipeline._opt_bool({"k": "0"}, "k", True))
            self.assertTrue(core_pipeline._opt_bool({"k": "true"}, "k", False))

        # _configure_window_drop 按 renderer 正确分流，非 edgechromium 走回退绑定且不注入 __quanmoDirectDrop
        class _FakeEvent:
            def __init__(self):
                self.handlers = []

            def __iadd__(self, fn):
                self.handlers.append(fn)
                return self

            def fire(self, *args):
                for h in self.handlers:
                    res = h(*args)
                    assert res is not False, "initialized handler must not return False"

        class _FakeWindow:
            def __init__(self):
                self.evals = []
                self.events = type("E", (), {"initialized": _FakeEvent(), "loaded": _FakeEvent()})()

            def evaluate_js(self, code):
                self.evals.append(code)

        fallback_calls = []
        with mock.patch.object(main, "_install_webview2_drop_hook", return_value=True) as m_hook, \
             mock.patch.object(main, "_bind_drag_and_drop", side_effect=lambda *a: fallback_calls.append(a)):
            w_mshtml = _FakeWindow()
            main._configure_window_drop(w_mshtml, bridge, app_api)
            w_mshtml.events.initialized.fire("mshtml")
            w_mshtml.events.loaded.fire()
            self.assertEqual(m_hook.call_count, 0)
            self.assertEqual(len(fallback_calls), 1)
            self.assertEqual(w_mshtml.evals, [])

            w_edge = _FakeWindow()
            main._configure_window_drop(w_edge, bridge, app_api)
            w_edge.events.initialized.fire("edgechromium")
            w_edge.events.loaded.fire()
            self.assertEqual(m_hook.call_count, 1)
            self.assertEqual(len(fallback_calls), 1)
            self.assertTrue(any("__quanmoDirectDrop = true" in s for s in w_edge.evals))

        # 确认 _remember_path_dir 不在调用 on_script_notify 的 UI 线程执行
        from webview.platforms import edgechromium

        caller_tid = threading.get_ident()
        remember_tids = []
        done = threading.Event()

        class _B:
            def call_frontend(self, *_a):
                done.set()

        class _A:
            def _remember_path_dir(self, _p):
                remember_tids.append(threading.get_ident())

        class _Obj:
            Path = r"C:\demo\a.pdf"

        class _Args:
            def get_WebMessageAsJson(self):
                return '"QuanMoDrop"'

            def get_AdditionalObjects(self):
                return [_Obj()]

        orig_notify = edgechromium.EdgeChrome.on_script_notify
        orig_patched = getattr(edgechromium.EdgeChrome, "_quanmo_drop_patched", False)
        try:
            edgechromium.EdgeChrome._quanmo_drop_patched = False
            main._install_webview2_drop_hook(_B(), _A())
            edgechromium.EdgeChrome.on_script_notify(None, None, _Args())
            self.assertTrue(done.wait(timeout=2.0))
            self.assertEqual(len(remember_tids), 1)
            self.assertNotEqual(remember_tids[0], caller_tid)
        finally:
            edgechromium.EdgeChrome.on_script_notify = orig_notify
            edgechromium.EdgeChrome._quanmo_drop_patched = orig_patched

    # ---------- 12. v2.4.2 专项回归（流水线跨 pdf2img -> img2pdf 无损还原书签与页内链接） ----------
    def test_pipeline_preserves_bookmarks_and_internal_links_across_pdf2img_img2pdf_ocr_compress(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "标书主文档.pdf"
            doc = fitz.open()
            for idx, title in enumerate(["目录页", "第一章 总体方案", "第二章 实施计划"], 1):
                p = doc.new_page(width=595, height=842)
                img = _make_text_image([f"{title} 泉墨工坊第{idx}页"], size=(900, 260))
                buf = io.BytesIO()
                img.save(buf, format="PNG")
                p.insert_image(fitz.Rect(40, 80, 550, 240), stream=buf.getvalue())

            # 正文目录页可点击内部跳转链接 + 安全外部链接 + 危险 javascript 链接（应被过滤）
            doc[0].insert_link({
                "kind": fitz.LINK_GOTO,
                "from": fitz.Rect(60, 120, 320, 150),
                "page": 1,
                "to": fitz.Point(72, 260),
            })
            doc[0].insert_link({
                "kind": fitz.LINK_GOTO,
                "from": fitz.Rect(60, 160, 320, 190),
                "page": 2,
                "to": fitz.Point(72, 310),
            })
            doc[0].insert_link({
                "kind": fitz.LINK_URI,
                "from": fitz.Rect(60, 200, 320, 225),
                "uri": "https://example.com/tender",
            })
            doc[0].insert_link({
                "kind": fitz.LINK_URI,
                "from": fitz.Rect(60, 230, 320, 255),
                "uri": "javascript:alert(1)",
            })

            # 多级中文书签（含精确 Y 坐标、空容器分组与安全外链）
            doc.set_toc([
                [1, "目录", 1, {"kind": fitz.LINK_GOTO, "page": 0, "to": fitz.Point(72, 80)}],
                [1, "第一章 总体方案", 2, {"kind": fitz.LINK_GOTO, "page": 1, "to": fitz.Point(72, 260)}],
                [2, "1.1 核心架构", 2, {"kind": fitz.LINK_GOTO, "page": 1, "to": fitz.Point(72, 420)}],
                [1, "第二章 实施计划", 3, {"kind": fitz.LINK_GOTO, "page": 2, "to": fitz.Point(72, 310)}],
                [2, "参考分组", -1, {"kind": fitz.LINK_NONE}],
                [3, "在线说明", -1, {"kind": fitz.LINK_URI, "uri": "https://example.com/help"}],
            ])
            doc.save(str(src))
            doc.close()

            steps = ["pdf2img", "img2pdf", "compress"]
            if core_ocr.get_shared_rapidocr_engine(use_cls=False) is not None:
                steps = ["pdf2img", "img2pdf", "ocr", "compress"]

            res = core_pipeline.run_pipeline(
                str(src),
                steps,
                {"p2i_edge": 1200, "p2i_quality": 88, "comp_size": 20, "comp_unit": "MB", "ocr_enhance": "fast"},
            )
            self.assertEqual(res["status"], "success", res)
            out_pdf = Path(res["data"]["output_path"])
            self.assertTrue(out_pdf.is_file())

            with fitz.open(str(out_pdf)) as out_doc:
                self.assertEqual(len(out_doc), 3)
                toc = out_doc.get_toc(simple=False)
                self.assertEqual(len(toc), 6, f"Expected all 6 bookmarks preserved, got {toc}")
                self.assertEqual(
                    [(row[0], row[1], row[2]) for row in toc],
                    [
                        (1, "目录", 1),
                        (1, "第一章 总体方案", 2),
                        (2, "1.1 核心架构", 2),
                        (1, "第二章 实施计划", 3),
                        (2, "参考分组", -1),
                        (3, "在线说明", -1),
                    ],
                )
                # 校验 Y 坐标大致保留（允许 DPI 取整带来的微小缩放偏差）
                ch1_to = toc[1][3].get("to")
                self.assertIsNotNone(ch1_to)
                self.assertAlmostEqual(ch1_to.y, 260.0, delta=10.0)
                self.assertEqual(toc[5][3].get("uri"), "https://example.com/help")

                # 校验目录页内部跳转链接与安全外链均已保留，危险 javascript 链接被剔除
                p0_links = out_doc[0].get_links()
                goto_pages = sorted(l["page"] for l in p0_links if l.get("kind") == fitz.LINK_GOTO)
                uris = [l.get("uri") for l in p0_links if l.get("kind") == fitz.LINK_URI]
                self.assertEqual(goto_pages, [1, 2])
                self.assertEqual(uris, ["https://example.com/tender"])

                if "ocr" in steps:
                    full_txt = "".join(p.get_text("text") for p in out_doc)
                    self.assertIn("泉墨工坊", full_txt)

    def test_pipeline_bookmarks_survive_merge_rmblank_rotated_and_level_jumps(self):
        with tempfile.TemporaryDirectory() as td:
            # 1) 两份带书签和页内链接的 PDF 经 pdf2img -> img2pdf -> pdfmerge 后，书签变为子书签且第二份链接自动偏移
            f1 = Path(td) / "第一册.pdf"
            f2 = Path(td) / "第二册.pdf"

            d1 = fitz.open()
            d1.new_page(width=400, height=500).insert_text((30, 50), "Vol1 P1")
            d1.new_page(width=400, height=500).insert_text((30, 50), "Vol1 P2")
            d1.set_toc([[1, "第一册总览", 1], [2, "第一册细则", 2]])
            d1.save(str(f1))
            d1.close()

            d2 = fitz.open()
            p_rot = d2.new_page(width=400, height=600)
            p_rot.set_cropbox(fitz.Rect(20, 30, 380, 570))
            p_rot.set_rotation(90)
            d2[0].insert_text((30, 50), "Vol2 Rotated P1")
            d2.new_page(width=400, height=500).insert_text((30, 50), "Vol2 P2")
            d2[0].insert_link({"kind": fitz.LINK_GOTO, "from": fitz.Rect(40, 40, 200, 80), "page": 1})
            d2.set_toc([[1, "第二册横版章", 1], [2, "第二册末页", 2]])
            d2.save(str(f2))
            d2.close()

            r_merge = core_pipeline.run_pipeline(
                [str(f1), str(f2)],
                ["pdf2img", "img2pdf", "pdfmerge"],
                {"p2i_edge": 800, "p2i_quality": 85, "merge_name": "合订标书.pdf"},
            )
            self.assertEqual(r_merge["status"], "success", r_merge)
            with fitz.open(r_merge["data"]["output_path"]) as mdoc:
                self.assertEqual(len(mdoc), 4)
                toc = mdoc.get_toc(simple=True)
                self.assertEqual(
                    toc,
                    [
                        [1, "第一册", 1],
                        [2, "第一册总览", 1],
                        [3, "第一册细则", 2],
                        [1, "第二册", 3],
                        [2, "第二册横版章", 3],
                        [3, "第二册末页", 4],
                    ],
                )
                # 第二册第 1 页（合并后 index=2）上的内部链接应指向合并后第 4 页（index=3）
                p2_goto = [l["page"] for l in mdoc[2].get_links() if l.get("kind") == fitz.LINK_GOTO]
                self.assertEqual(p2_goto, [3])

            # 2) rmblank -> pdf2img -> img2pdf 先清理空白页（自动前移书签）再转图合图，书签保持修正后页码
            fb = Path(td) / "含空白页文档.pdf"
            db = fitz.open()
            db.new_page(width=400, height=500).insert_text((40, 80), "Page 1 Content")
            db.new_page(width=400, height=500)  # 空白页（第 2 页）
            db.new_page(width=400, height=500).insert_text((40, 80), "Page 3 Content")
            db.set_toc([[1, "开头", 1], [1, "结尾", 3]])
            db.save(str(fb))
            db.close()

            r_blank = core_pipeline.run_pipeline(
                str(fb),
                ["rmblank", "pdf2img", "img2pdf"],
                {"p2i_edge": 600, "p2i_quality": 85},
            )
            self.assertEqual(r_blank["status"], "success", r_blank)
            with fitz.open(r_blank["data"]["output_path"]) as bdoc:
                self.assertEqual(len(bdoc), 2)
                self.assertEqual(bdoc.get_toc(simple=True), [[1, "开头", 1], [1, "结尾", 2]])

            # 3) _restore_pdf_structure 能容错异常跨级书签（如 level 1 -> level 4 或首条 level 3）
            plain_pdf = Path(td) / "plain.pdf"
            dp = fitz.open()
            dp.new_page(width=300, height=400)
            dp.new_page(width=300, height=400)
            dp.save(str(plain_pdf))
            dp.close()

            malformed_snap = {
                "page_count": 2,
                "page_sizes": [(300.0, 400.0), (300.0, 400.0)],
                "toc": [
                    {"lvl": 3, "title": "首条跨级", "kind": fitz.LINK_GOTO, "page": 1},
                    {"lvl": 6, "title": "大幅跳级", "kind": fitz.LINK_GOTO, "page": 2},
                ],
                "page_links": {},
            }
            r_toc, r_lnk = core_pipeline._restore_pdf_structure(plain_pdf, malformed_snap)
            self.assertEqual((r_toc, r_lnk), (2, 0))
            with fitz.open(str(plain_pdf)) as pdoc:
                self.assertEqual(pdoc.get_toc(simple=True), [[1, "首条跨级", 1], [2, "大幅跳级", 2]])

    def test_v242_audit_named_dest_uri_injection_collapse_merge_and_cjk_compress(self):
        import core_compress

        with tempfile.TemporaryDirectory() as td:
            # 1) 真实 Word 风格 LINK_NAMED（/Names/Dests、/FitH、/XYZ null Y null）在书签与页内链接中均须完整保留
            raw_pdf = Path(td) / "raw_word.pdf"
            word_pdf = Path(td) / "word_named.pdf"
            d0 = fitz.open()
            for i in range(3):
                d0.new_page(width=595, height=842).insert_text((72, 100), f"Page {i + 1}")
            d0.save(str(raw_pdf))
            d0.close()

            with fitz.open(str(raw_pdf)) as d:
                p1_xref, p2_xref = d[1].xref, d[2].xref
                dests_xref = d.get_new_xref()
                d.update_object(
                    dests_xref,
                    f"<</Names[(_Toc1)[{p1_xref} 0 R/XYZ 72 600 0](_Toc2)[{p2_xref} 0 R/FitH 500]]>>",
                )
                names_xref = d.get_new_xref()
                d.update_object(names_xref, f"<</Dests {dests_xref} 0 R>>")
                cat = d.pdf_catalog()
                d.xref_set_key(cat, "Names", f"{names_xref} 0 R")

                a1 = d.get_new_xref()
                d.update_object(a1, "<</Type/Annot/Subtype/Link/Rect[50 700 300 730]/A<</S/GoTo/D(_Toc1)>>>>")
                a2 = d.get_new_xref()
                d.update_object(a2, f"<</Type/Annot/Subtype/Link/Rect[50 650 300 680]/Dest[{p2_xref} 0 R/FitH 500]>>")
                a3 = d.get_new_xref()
                d.update_object(a3, f"<</Type/Annot/Subtype/Link/Rect[50 600 300 630]/A<</S/GoTo/D[{p1_xref} 0 R/XYZ null 542 null]>>>>")
                # 含特殊字符 /Link、未闭合括号与 PDF 动作注入载荷的 URI 链接
                a4 = d.get_new_xref()
                d.update_object(
                    a4,
                    "<</Type/Annot/Subtype/Link/Rect[50 550 300 580]/A<</S/URI/URI(https://example.com/Link/a\\)b)>>>>",
                )
                a5 = d.get_new_xref()
                d.update_object(
                    a5,
                    "<</Type/Annot/Subtype/Link/Rect[50 500 300 530]/A<</S/URI/URI(https://example.com/\\)>>/A<</S/JavaScript/JS\\(alert\\(1\\)\\)>>)>>>>",
                )
                d.xref_set_key(d[0].xref, "Annots", f"[{a1} 0 R {a2} 0 R {a3} 0 R {a4} 0 R {a5} 0 R]")

                o_root, o1, o2 = d.get_new_xref(), d.get_new_xref(), d.get_new_xref()
                d.update_object(o1, f"<</Title(NamedCh1)/Parent {o_root} 0 R/Next {o2} 0 R/Dest(_Toc1)>>")
                d.update_object(o2, f"<</Title(NamedCh2)/Parent {o_root} 0 R/Prev {o1} 0 R/Dest(_Toc2)>>")
                d.update_object(o_root, f"<</Type/Outlines/First {o1} 0 R/Last {o2} 0 R/Count 2>>")
                d.xref_set_key(cat, "Outlines", f"{o_root} 0 R")
                d.save(str(word_pdf))

            r_w = core_pipeline.run_pipeline(
                str(word_pdf),
                ["pdf2img", "img2pdf"],
                {"p2i_edge": 800, "p2i_quality": 85},
            )
            self.assertEqual(r_w["status"], "success", r_w)
            with fitz.open(r_w["data"]["output_path"]) as wdoc:
                wtoc = wdoc.get_toc(simple=False)
                self.assertEqual([(r[0], r[1], r[2]) for r in wtoc], [(1, "NamedCh1", 2), (1, "NamedCh2", 3)])
                # _Toc1 的 PDF y=600（页高 842）-> 视觉 y=242；_Toc2 的 /FitH 500 -> 视觉 y=342
                self.assertAlmostEqual(wtoc[0][3]["to"].y, 242.0, delta=10.0)
                self.assertAlmostEqual(wtoc[1][3]["to"].y, 342.0, delta=10.0)

                wlinks = wdoc[0].get_links()
                gotos = [l for l in wlinks if l.get("kind") == fitz.LINK_GOTO]
                uris = [l for l in wlinks if l.get("kind") == fitz.LINK_URI]
                self.assertEqual(sorted(l["page"] for l in gotos), [1, 1, 2])
                self.assertEqual(len(uris), 2)
                self.assertIn("https://example.com/Link/a)b", [l["uri"] for l in uris])
                # 严禁任何 /JavaScript 或 /Launch 注入动作
                self.assertTrue(all(l.get("kind") in (fitz.LINK_GOTO, fitz.LINK_URI) for l in wlinks))

            # 校验 _is_safe_uri 拒绝控制字符（含紧跟 :// 之后的 NUL）与空路径协议
            self.assertFalse(core_pipeline._is_safe_uri("https:"))
            self.assertFalse(core_pipeline._is_safe_uri("https://\x00foo"))
            self.assertFalse(core_pipeline._is_safe_uri("https://example.com/\nfoo"))
            self.assertFalse(core_pipeline._is_safe_uri("https://example.com/\x00foo"))

            # 2) 校验 collapse 语义与 /Type /Outlines 根 /Count 不变负，以及 core_pdf_merge 不丢容器书签不错挂子级
            col_pdf = Path(td) / "collapse_src.pdf"
            dc = fitz.open()
            for i in range(3):
                dc.new_page(width=400, height=500).insert_text((30, 50), f"C{i+1}")
            # 注意 set_toc 的 collapse 挂在子节点上表示父节点折叠，配合 collapse=0
            dc.set_toc(
                [
                    [1, "第一章折叠", 1, {"kind": fitz.LINK_GOTO, "page": 0, "to": fitz.Point(40, 120), "bold": True}],
                    [2, "1.1 子节", 1, {"kind": fitz.LINK_GOTO, "page": 0, "collapse": True}],
                    [1, "第二章空容器", -1, {"kind": fitz.LINK_NONE}],
                    [2, "2.1 归属第二章", 2, {"kind": fitz.LINK_GOTO, "page": 1, "to": fitz.Point(40, 220)}],
                    [2, "2.2 外部链接", -1, {"kind": fitz.LINK_URI, "uri": "https://example.com/spec"}],
                    [1, "第三章展开", 3, {"kind": fitz.LINK_GOTO, "page": 2}],
                    [2, "3.1 展开子节", 3, {"kind": fitz.LINK_GOTO, "page": 2}],
                ],
                collapse=0,
            )
            dc.save(str(col_pdf))
            dc.close()

            r_col = core_pipeline.run_pipeline(str(col_pdf), ["pdf2img", "img2pdf"], {"p2i_edge": 600, "p2i_quality": 85})
            self.assertEqual(r_col["status"], "success", r_col)
            restored_col = Path(r_col["data"]["output_path"])
            with fitz.open(str(restored_col)) as rdoc:
                rtoc = rdoc.get_toc(simple=False)
                self.assertTrue(rtoc[0][3].get("collapse"))
                self.assertFalse(rtoc[5][3].get("collapse"))
                # 检查 /Outlines 根节点 /Count 必须为正整数（绝不能为负数或 0）
                cat_obj = rdoc.xref_object(rdoc.pdf_catalog())
                m_ol = re.search(r"/Outlines\s+(\d+)\s+0\s+R", cat_obj)
                self.assertIsNotNone(m_ol)
                ol_obj = rdoc.xref_object(int(m_ol.group(1)))
                m_cnt = re.search(r"/Count\s+(-?\d+)", ol_obj)
                self.assertIsNotNone(m_cnt, ol_obj)
                self.assertGreater(int(m_cnt.group(1)), 0, ol_obj)

            # 合并 col_pdf + col_pdf 验证容器书签不丢、子节 2.1 不错挂到第一章、外链与 Y 坐标均保留
            other_pdf = Path(td) / "other.pdf"
            shutil.copy2(restored_col, other_pdf)
            r_mg = core_pdf_merge.run_pdf_merge([str(restored_col), str(other_pdf)], "结构合并.pdf", True, 0)
            self.assertEqual(r_mg["status"], "success", r_mg)
            with fitz.open(r_mg["data"]["output_path"]) as mgdoc:
                mgtoc = mgdoc.get_toc(simple=False)
                # 第一份文档内，第二章空容器必须在 level 2，其子节 2.1 在 level 3，且紧随第二章空容器之后
                titles_lvls = [(row[0], row[1], row[2]) for row in mgtoc]
                idx_c2 = titles_lvls.index((2, "第二章空容器", -1))
                self.assertEqual(titles_lvls[idx_c2 + 1], (3, "2.1 归属第二章", 2))
                self.assertEqual(titles_lvls[idx_c2 + 2], (3, "2.2 外部链接", -1))
                self.assertEqual(mgtoc[idx_c2 + 2][3].get("uri"), "https://example.com/spec")
                self.assertAlmostEqual(mgtoc[idx_c2 + 1][3]["to"].y, 220.0, delta=10.0)

            # 3) 极严苛目标大小压缩含 china-ss 可搜索中文 OCR 层 PDF 时，不得经 Ghostscript 损坏中文检索层
            ocr_pdf = Path(td) / "searchable_cjk.pdf"
            do = fitz.open()
            pg = do.new_page(width=595, height=842)
            # 写入高熵彩色噪点大图迫使智能模式触发深度压缩路径
            rng = np.random.default_rng(42)
            noise = rng.integers(0, 255, size=(1200, 900, 3), dtype=np.uint8)
            img_buf = io.BytesIO()
            Image.fromarray(noise).save(img_buf, format="JPEG", quality=95)
            pg.insert_image(fitz.Rect(0, 0, 595, 842), stream=img_buf.getvalue())
            pg.insert_text((72, 120), "泉墨工坊可搜索中文检测文本", fontname="china-ss", fontsize=16, render_mode=3)
            do.set_toc([[1, "中文书签标题", 1]])
            do.save(str(ocr_pdf))
            do.close()

            self.assertTrue(core_compress._pdf_has_unembedded_cjk_cid_font(ocr_pdf))
            orig_ocr_sz = ocr_pdf.stat().st_size
            # smart_mode=False 直接验证 _pymupdf_deep_compress_pdf_pass 确实生效并大幅压小体积且不损坏中文层
            r_cmp = core_compress.run_compress(str(ocr_pdf), 80, "KB", False)
            self.assertEqual(r_cmp["status"], "success", r_cmp)
            cmp_out = Path(r_cmp["data"]["output_path"])
            self.assertLess(cmp_out.stat().st_size, orig_ocr_sz * 0.25)
            with fitz.open(str(cmp_out)) as cdoc:
                extracted_txt = cdoc[0].get_text("text")
                self.assertIn("泉墨工坊可搜索中文检测文本", extracted_txt)
                self.assertEqual(cdoc.get_toc(simple=True), [[1, "中文书签标题", 1]])

            # 4) 纯文字（无图）china-ss PDF 极小目标也不得返回压缩失败 error
            pure_cjk = Path(td) / "pure_cjk.pdf"
            dp2 = fitz.open()
            dp2.new_page(width=595, height=842).insert_text((72, 120), "纯文本中文层", fontname="china-ss", fontsize=16)
            dp2.save(str(pure_cjk))
            dp2.close()
            r_pure = core_compress.run_compress(str(pure_cjk), 1, "KB", True)
            self.assertEqual(r_pure["status"], "success", r_pure)
            with fitz.open(r_pure["data"]["output_path"]) as pdoc2:
                self.assertIn("纯文本中文层", pdoc2[0].get_text("text"))


if __name__ == "__main__":
    unittest.main()
