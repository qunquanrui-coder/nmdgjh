# -*- coding: utf-8 -*-

import io
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import fitz
from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from PIL import Image

ROOT_DIR = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

import app_api
import bridge
import build_modern
import core_pipeline
import core_word_format


def _make_sample_png_bytes() -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (40, 20), (30, 120, 210)).save(buf, format="PNG")
    return buf.getvalue()


class WordFormatTests(unittest.TestCase):
    def tearDown(self):
        bridge.reset_cancel()

    def test_multilevel_headings_clear_theme_and_keep_schema_order_and_objects(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "标书草案.docx"
            doc = Document()

            # 1) 标题 1：带 themeFont / themeColor / 手刷蓝字与节分隔符 sectPr，验证彻底清除主题并保 sectPr 末位
            h1 = doc.add_heading("", level=1)
            r1 = h1.add_run("第一章 项目总体方案")
            rPr = r1._element.get_or_add_rPr()
            rFonts = OxmlElement("w:rFonts")
            rFonts.set(qn("w:eastAsiaTheme"), "minorEastAsia")
            rFonts.set(qn("w:asciiTheme"), "majorHAnsi")
            rPr.append(rFonts)
            col = OxmlElement("w:color")
            col.set(qn("w:val"), "2F5496")
            col.set(qn("w:themeColor"), "accent1")
            rPr.append(col)
            # 插入书签锚点与一个 sectPr（分节符必须在 pPr 末尾）
            bm = OxmlElement("w:bookmarkStart")
            bm.set(qn("w:id"), "1")
            bm.set(qn("w:name"), "_TocHeading1")
            h1._element.insert(1, bm)
            pPr1 = h1._element.get_or_add_pPr()
            pPr1.append(OxmlElement("w:sectPr"))

            # 2) 标题 2：内置 Heading 2，并在同一段落附带内嵌图片（图片 run 不应被破坏）
            h2 = doc.add_heading("1.1 核心架构 Architecture", level=2)
            pic_run = h2.add_run()
            pic_run.add_picture(io.BytesIO(_make_sample_png_bytes()))

            # 3) 标题 3：通过段落显式 w:outlineLvl=2（无 Heading 样式）识别为 3 级标题
            h3 = doc.add_paragraph("1.1.1 安全合规设计")
            pPr3 = h3._element.get_or_add_pPr()
            ol3 = OxmlElement("w:outlineLvl")
            ol3.set(qn("w:val"), "2")
            pPr3.append(ol3)

            # 4) 目录段（TOC 1），不应被当作标题或正文改写
            toc_p = doc.add_paragraph("第一章 项目总体方案\t1")
            toc_rPr = toc_p.runs[0]._element.get_or_add_rPr()
            toc_col = OxmlElement("w:color")
            toc_col.set(qn("w:val"), "AA11BB")
            toc_rPr.append(toc_col)
            pPr_toc = toc_p._element.get_or_add_pPr()
            fld_r = OxmlElement("w:r")
            instr = OxmlElement("w:instrText")
            instr.text = "TOC \\o '1-3'"
            fld_r.append(instr)
            toc_p._element.append(fld_r)

            # 5) 普通正文
            body_p = doc.add_paragraph("这是正文说明段落。")

            doc.save(str(src))
            orig_bytes = src.read_bytes()

            cfg = {
                "preset": "gov",
                "line_rule": "exact",
                "line_value": 28,
                "headings": {
                    "1": {"enabled": True, "cn_font": "黑体", "en_font": "Times New Roman", "size_pt": "三号", "bold": False, "italic": False, "color": "#112233", "align": "center", "space_before": 12, "space_after": 6},
                    "2": {"enabled": True, "cn_font": "楷体_GB2312", "en_font": "Arial", "size_pt": "四号", "bold": True, "italic": True, "color": "#000000", "align": "left", "space_before": 8, "space_after": 4},
                    "3": {"enabled": True, "cn_font": "仿宋_GB2312", "en_font": "Times New Roman", "size_pt": "小四", "bold": True, "italic": False, "color": "#000000", "align": "left", "space_before": 4, "space_after": 2},
                },
                "body": {"enabled": False},
                "tables": {"enabled": False},
            }

            res = core_word_format.run_word_format(str(src), cfg)
            self.assertEqual(res["status"], "success", res)
            self.assertEqual(src.read_bytes(), orig_bytes)
            out_path = Path(res["data"]["output_path"])
            self.assertEqual(out_path.name, "标书草案_已排版.docx")
            self.assertEqual(res["data"]["total_headings"], 3)

            out_doc = Document(str(out_path))
            # 验证 H1：中文字体/西文字体/字号/显式不加粗/无主题残留/颜色/对齐/sectPr 仍在 pPr 最后
            oh1 = out_doc.paragraphs[0]
            or1_rPr = oh1.runs[0]._element.find(qn("w:rPr"))
            or1_fonts = or1_rPr.find(qn("w:rFonts"))
            self.assertEqual(or1_fonts.get(qn("w:eastAsia")), "黑体")
            self.assertEqual(or1_fonts.get(qn("w:ascii")), "Times New Roman")
            self.assertIsNone(or1_fonts.get(qn("w:eastAsiaTheme")))
            self.assertIsNone(or1_fonts.get(qn("w:asciiTheme")))
            self.assertEqual(or1_rPr.find(qn("w:sz")).get(qn("w:val")), "32")  # 三号 = 16pt = 32 half-pt
            self.assertEqual(or1_rPr.find(qn("w:b")).get(qn("w:val")), "0")  # 显式关闭加粗
            or1_col = or1_rPr.find(qn("w:color"))
            self.assertEqual(or1_col.get(qn("w:val")), "112233")
            self.assertIsNone(or1_col.get(qn("w:themeColor")))
            # 书签锚点完整保留
            self.assertIsNotNone(oh1._element.find(qn("w:bookmarkStart")))
            # pPr 子元素顺序校验：sectPr 必须在最后，rPr 在 spacing/jc 之后
            opPr1 = oh1._element.find(qn("w:pPr"))
            child_tags = [c.tag for c in list(opPr1)]
            self.assertEqual(child_tags[-1], qn("w:sectPr"), f"sectPr must remain last in pPr: {child_tags}")
            self.assertLess(child_tags.index(qn("w:spacing")), child_tags.index(qn("w:rPr")))
            self.assertLess(child_tags.index(qn("w:jc")), child_tags.index(qn("w:rPr")))
            self.assertEqual(opPr1.find(qn("w:spacing")).get(qn("w:line")), "560")  # 28pt * 20
            self.assertEqual(opPr1.find(qn("w:spacing")).get(qn("w:lineRule")), "exact")

            # 验证 H2 内嵌图片依然完整存在，文字 run 为楷体_GB2312 / 四号 (28 half-pt) / 斜体
            oh2 = out_doc.paragraphs[1]
            self.assertIsNotNone(oh2._element.find(f".//{qn('w:drawing')}"))
            or2_rPr = oh2.runs[0]._element.find(qn("w:rPr"))
            self.assertEqual(or2_rPr.find(qn("w:rFonts")).get(qn("w:eastAsia")), "楷体_GB2312")
            self.assertEqual(or2_rPr.find(qn("w:sz")).get(qn("w:val")), "28")
            self.assertIsNotNone(or2_rPr.find(qn("w:i")))
            self.assertNotEqual(or2_rPr.find(qn("w:i")).get(qn("w:val")), "0")

            # 验证 H3 (outlineLvl=2) 规整为仿宋_GB2312 / 小四 (24 half-pt)
            oh3 = out_doc.paragraphs[2]
            or3_rPr = oh3.runs[0]._element.find(qn("w:rPr"))
            self.assertEqual(or3_rPr.find(qn("w:rFonts")).get(qn("w:eastAsia")), "仿宋_GB2312")
            self.assertEqual(or3_rPr.find(qn("w:sz")).get(qn("w:val")), "24")

            # 验证 TOC 段原颜色未被改动
            otoc = out_doc.paragraphs[3]
            self.assertEqual(otoc.runs[0]._element.find(qn("w:rPr")).find(qn("w:color")).get(qn("w:val")), "AA11BB")

            # 验证内置 Heading 1 样式定义内 pPr 排在 rPr 之前
            h1_style_el = out_doc.styles["Heading 1"]._element
            st_tags = [c.tag for c in list(h1_style_el)]
            self.assertLess(st_tags.index(qn("w:pPr")), st_tags.index(qn("w:rPr")))

    def test_fake_heading_preview_promotion_body_and_merged_tables(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "手打标题文档.docx"
            doc = Document()
            doc.add_paragraph("第一章 建设背景")
            doc.add_paragraph("（一）总体建设目标")
            doc.add_paragraph("1.1.1 技术架构与指标")
            doc.add_paragraph("1. 这是一句带句号的正文编号说明，不应被识别为标题。")
            doc.add_paragraph("常规正文说明段落内容。")

            tbl = doc.add_table(rows=2, cols=2)
            tbl.cell(0, 0).text = "指标名称"
            tbl.cell(0, 1).text = "目标要求"
            tbl.cell(1, 0).merge(tbl.cell(1, 1))
            tbl.cell(1, 0).text = "合并单元格内容"
            doc.save(str(src))

            # 关闭假标题时应为 0；开启后精准命中 3 个假标题且不误伤带句号正文
            p_strict = core_word_format.preview_word_format(str(src), False)
            self.assertEqual(p_strict["status"], "success")
            self.assertEqual(p_strict["data"]["total_headings"], 0)

            p_fake = core_word_format.preview_word_format(str(src), True)
            self.assertEqual(p_fake["status"], "success")
            self.assertEqual(p_fake["data"]["total_headings"], 3)
            self.assertEqual(p_fake["data"]["fake_count"], 3)

            res = core_word_format.run_word_format(
                str(src),
                {
                    "preset": "tender",
                    "detect_fake_headings": True,
                    "promote_fake_outline": True,
                    "body": {"enabled": True, "cn_font": "仿宋", "en_font": "Times New Roman", "size_pt": 12, "first_line_chars": 2},
                    "tables": {"enabled": True, "cn_font": "宋体", "en_font": "Arial", "size_pt": 10.5, "bold_header": True},
                },
            )
            self.assertEqual(res["status"], "success", res)
            self.assertEqual(res["data"]["total_headings"], 3)
            self.assertEqual(res["data"]["fake_promoted"], 3)
            self.assertEqual(res["data"]["body_count"], 2)
            self.assertEqual(res["data"]["table_para_count"], 3)  # 合并单元格去重后仅 3 个单元格段落

            out_doc = Document(res["data"]["output_path"])
            # 校验 3 个假标题已被提升为正式 w:outlineLvl (0, 1, 2)
            self.assertEqual(out_doc.paragraphs[0]._element.find(qn("w:pPr")).find(qn("w:outlineLvl")).get(qn("w:val")), "0")
            self.assertEqual(out_doc.paragraphs[1]._element.find(qn("w:pPr")).find(qn("w:outlineLvl")).get(qn("w:val")), "1")
            self.assertEqual(out_doc.paragraphs[2]._element.find(qn("w:pPr")).find(qn("w:outlineLvl")).get(qn("w:val")), "2")
            # 正文带句号编号不被提升为大纲，而是按正文首行缩进 2 字符规整
            body_pPr = out_doc.paragraphs[3]._element.find(qn("w:pPr"))
            self.assertIsNone(body_pPr.find(qn("w:outlineLvl")))
            self.assertEqual(body_pPr.find(qn("w:ind")).get(qn("w:firstLineChars")), "200")
            self.assertEqual(out_doc.paragraphs[3].runs[0]._element.find(qn("w:rPr")).find(qn("w:rFonts")).get(qn("w:eastAsia")), "仿宋")

            # 表格首行加粗，第二行合并单元格字体为宋体五号 (21 half-pt)
            hdr_rPr = out_doc.tables[0].cell(0, 0).paragraphs[0].runs[0]._element.find(qn("w:rPr"))
            self.assertIsNotNone(hdr_rPr.find(qn("w:b")))
            cell_rPr = out_doc.tables[0].cell(1, 0).paragraphs[0].runs[0]._element.find(qn("w:rPr"))
            self.assertEqual(cell_rPr.find(qn("w:sz")).get(qn("w:val")), "21")

    def test_folder_batch_validation_and_pipeline_integration(self):
        with tempfile.TemporaryDirectory() as td:
            d1 = Path(td) / "a.docx"
            d2 = Path(td) / "b.docx"
            bak = Path(td) / "a.blankbak.docx"
            for f, title in ((d1, "第一份标题"), (d2, "第二份标题"), (bak, "备份不应处理")):
                doc = Document()
                doc.add_heading(title, level=1)
                doc.add_paragraph("正文内容")
                doc.save(str(f))

            # 1) 参数校验拒绝非法值
            self.assertEqual(core_word_format.run_word_format(str(d1), {"headings": {"1": {"size_pt": True}}})["status"], "error")
            self.assertEqual(core_word_format.run_word_format(str(d1), {"headings": {"1": {"size_pt": float("inf")}}})["status"], "error")
            self.assertEqual(core_word_format.run_word_format(str(d1), {"headings": {"1": {"color": "#xyz"}}})["status"], "error")
            all_off = {str(i): {"enabled": False} for i in range(1, 7)}
            self.assertEqual(
                core_word_format.run_word_format(str(d1), {"headings": all_off, "body": {"enabled": False}, "tables": {"enabled": False}})["status"],
                "error",
            )

            # 2) 文件夹批量排版：跳过 .blankbak，输出至「已排版」子目录
            r_dir = core_word_format.run_word_format(td, {"preset": "report"})
            self.assertEqual(r_dir["status"], "success", r_dir)
            out_dir = Path(r_dir["data"]["output_path"])
            self.assertTrue(out_dir.is_dir())
            self.assertEqual(sorted(p.name for p in out_dir.glob("*.docx")), ["a.docx", "b.docx"])

            # 3) 流水线集成：wordformat 单步 + 混合文件 [docx, pdf] 直通 + 纯 pdf 空跑拦截
            orig_d1_bytes = d1.read_bytes()
            r_pipe = core_pipeline.run_pipeline(
                str(d1),
                ["wordformat"],
                {"word_format_config": {"preset": "gov"}},
            )
            self.assertEqual(r_pipe["status"], "success", r_pipe)
            self.assertEqual(d1.read_bytes(), orig_d1_bytes)
            p_out = Path(r_pipe["data"]["output_path"])
            self.assertEqual(p_out.name, "a_流水线产出.docx")
            p_doc = Document(str(p_out))
            self.assertEqual(
                p_doc.paragraphs[0].runs[0]._element.find(qn("w:rPr")).find(qn("w:rFonts")).get(qn("w:eastAsia")),
                "黑体",
            )

            sample_pdf = Path(td) / "plain.pdf"
            fp = fitz.open()
            fp.new_page(width=300, height=400).insert_text((30, 50), "pdf text")
            fp.save(str(sample_pdf))
            fp.close()

            # 纯 PDF 仅跑 wordformat 应报零生效错误
            r_noop = core_pipeline.run_pipeline(str(sample_pdf), ["wordformat"], {"wfmt_preset": "tender"})
            self.assertEqual(r_noop["status"], "error")

            # 混合输入 [docx, pdf] 走 wordformat -> compress 正常完成
            r_mix = core_pipeline.run_pipeline(
                [str(d1), str(sample_pdf)],
                ["wordformat", "compress"],
                {"wfmt_preset": "tender", "comp_size": 20, "comp_unit": "MB"},
            )
            self.assertEqual(r_mix["status"], "success", r_mix)

            # 校验 app_api 懒加载映射与 build_modern 隐式导入声明完整
            self.assertEqual(app_api.LAZY_MODULE_MAP.get("run_word_format"), "core_word_format")
            self.assertEqual(app_api.LAZY_MODULE_MAP.get("preview_word_format"), "core_word_format")
            bm_src = (ROOT_DIR / "build_modern.py").read_text(encoding="utf-8")
            self.assertIn("--hidden-import=core_word_format", bm_src)
            self.assertEqual(app_api.APP_VERSION, build_modern.APP_VERSION)

    def test_audit_3level_inheritance_tracked_changes_toc_pageref_and_fake_precision(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "complex_audit.docx"
            doc = Document()

            # 1) 3 级样式继承链 LeafH -> MidH -> Heading 1（回归 pymalloc id() 复用截断缺陷）
            from docx.enum.style import WD_STYLE_TYPE
            mid = doc.styles.add_style("MidH", WD_STYLE_TYPE.PARAGRAPH)
            mid.base_style = doc.styles["Heading 1"]
            leaf = doc.styles.add_style("LeafH", WD_STYLE_TYPE.PARAGRAPH)
            leaf.base_style = mid
            p_leaf = doc.add_paragraph("三级继承链一级标题", style="LeafH")

            # 2) Heading 7 (w:outlineLvl=6) 挂在 Heading 1 下：不得误落回 H1，也不得当正文压扁
            p_h7 = doc.add_heading("七级高阶标题", level=1)
            ol7 = OxmlElement("w:outlineLvl")
            ol7.set(qn("w:val"), "6")
            p_h7._element.get_or_add_pPr().append(ol7)

            # 3) 仅包含修订插入 <w:ins> 与内联 <w:sdt> 的标题（para.text 为空但可见文本非空）
            p_ins = doc.add_heading("", level=2)
            p_ins._element.append(
                parse_xml(
                    f'<w:ins {nsdecls("w")} w:id="1" w:author="A">'
                    f'<w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>修订插入二级标题</w:t></w:r>'
                    f'</w:ins>'
                )
            )
            p_ins._element.append(
                parse_xml(
                    f'<w:sdt {nsdecls("w")}><w:sdtContent>'
                    f'<w:r><w:rPr><w:color w:val="00FF00"/></w:rPr><w:t>内联控件</w:t></w:r>'
                    f'</w:sdtContent></w:sdt>'
                )
            )

            # 4) 含 w14:textFill 艺术字覆盖的标题（应剥离 textFill 且新元素排在 w14 之前）
            p_w14 = doc.add_heading("艺术字标题", level=1)
            r_w14 = p_w14.runs[0]._element
            rPr_w14 = r_w14.get_or_add_rPr()
            rPr_w14.append(
                parse_xml(
                    '<w14:textFill xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">'
                    '<w14:solidFill><w14:srgbClr w14:val="0000FF"/></w14:solidFill></w14:textFill>'
                )
            )

            # 5) 含普通交叉引用 PAGEREF _Ref 的正文段（不得误判为 TOC 跳过）
            p_xref = doc.add_paragraph("详见第")
            p_xref._element.append(
                parse_xml(
                    f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="begin"/></w:r>'
                )
            )
            p_xref._element.append(
                parse_xml(
                    f'<w:r {nsdecls("w")}><w:instrText> PAGEREF _Ref998877 \\h </w:instrText></w:r>'
                )
            )
            p_xref._element.append(
                parse_xml(
                    f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="separate"/></w:r>'
                )
            )
            p_xref.add_run("5")
            p_xref._element.append(
                parse_xml(
                    f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="end"/></w:r>'
                )
            )
            p_xref.add_run("页。")

            # 6) 含行内图片及原生 OMML 公式的正文段在固定行距 28pt 下均必须降级为 atLeast 防裁切
            p_img_body = doc.add_paragraph("图示说明：")
            p_img_body.add_run().add_picture(io.BytesIO(_make_sample_png_bytes()))

            p_math_body = doc.add_paragraph("计算公式：")
            p_math_body._element.append(
                parse_xml(
                    f'<m:oMath {nsdecls("m")}><m:r><m:t>E=mc^2</m:t></m:r></m:oMath>'
                )
            )

            # 7) 假标题精准度验证（真假混合：含带空格与末尾独立计量单位负例及「项目/人员/年度」正例）
            for txt in (
                "一、 带空格的一级假标题",
                "（一） 带空格的二级假标题",
                "1.1. 带尾点的二级假标题",
                "1.1.1. 带尾点的三级假标题",
                "1.2 项目概述",
                "1.5万元",
                "1.5 万元",
                "99.9%可用性保障",
                "3.5mm音频接口",
                "3.5 mm",
                "2.5 公里",
                "2.5吨",
                "36.5℃",
                "2026.05.01 签署生效",
                "192.168.1.1 服务器IP",
                "1.2.3.4.5 版本号",
            ):
                doc.add_paragraph(txt)

            doc.save(str(src))

            import typing
            self.assertIn("paragraphs", typing.get_type_hints(core_word_format._compute_toc_paragraph_set))

            prev = core_word_format.preview_word_format(str(src), True)
            self.assertEqual(prev["status"], "success", prev)
            # 3 个真标题 (LeafH + p_ins + p_w14) + 5 个真假标题 = 8 个（p_h7 跳过，11 个小数/单位/日期/IP 均不被误判）
            self.assertEqual(prev["data"]["total_headings"], 8, prev["data"])
            self.assertEqual(prev["data"]["fake_count"], 5, prev["data"])

            res = core_word_format.run_word_format(
                str(src),
                {
                    "preset": "gov",
                    "detect_fake_headings": True,
                    "body": {"enabled": True, "cn_font": "仿宋_GB2312", "size_pt": 16, "line_rule": "exact", "line_value": 28, "first_line_chars": 2},
                },
            )
            self.assertEqual(res["status"], "success", res)
            out_doc = Document(res["data"]["output_path"])

            # LeafH 被正确识别为 H1 并规整为黑体，且显式写 firstLine="0" 防止继承缩进
            leaf_out = out_doc.paragraphs[0]
            self.assertEqual(leaf_out.runs[0]._element.find(qn("w:rPr")).find(qn("w:rFonts")).get(qn("w:eastAsia")), "黑体")
            self.assertEqual(leaf_out._element.find(qn("w:pPr")).find(qn("w:ind")).get(qn("w:firstLineChars")), "0")

            # p_h7 未被当作正文压扁为仿宋_GB2312
            h7_out = out_doc.paragraphs[1]
            h7_rPr = h7_out.runs[0]._element.find(qn("w:rPr"))
            self.assertIsNone(h7_rPr)

            # p_ins 内 <w:ins> 与 <w:sdt> 中的 run 均被规整为楷体_GB2312 #000000
            ins_runs = list(core_word_format._iter_inline_runs(out_doc.paragraphs[2]._element))
            self.assertEqual(len(ins_runs), 2)
            for rr in ins_runs:
                self.assertEqual(rr.find(qn("w:rPr")).find(qn("w:rFonts")).get(qn("w:eastAsia")), "楷体_GB2312")
                self.assertEqual(rr.find(qn("w:rPr")).find(qn("w:color")).get(qn("w:val")), "000000")

            # p_w14 的 w14:textFill 已被剥离
            w14_rPr = out_doc.paragraphs[3].runs[0]._element.find(qn("w:rPr"))
            self.assertEqual(len(w14_rPr.findall(core_word_format._W14_TEXTFILL_TAG)), 0)

            # 普通 PAGEREF _Ref 正文已被正常规整为仿宋_GB2312
            xref_out = out_doc.paragraphs[4]
            self.assertEqual(xref_out.runs[0]._element.find(qn("w:rPr")).find(qn("w:rFonts")).get(qn("w:eastAsia")), "仿宋_GB2312")

            # 含行内图片与原生 OMML 公式的正文在 exact 28pt 方案下均自动切为 atLeast 防裁切
            img_sp = out_doc.paragraphs[5]._element.find(qn("w:pPr")).find(qn("w:spacing"))
            self.assertEqual(img_sp.get(qn("w:lineRule")), "atLeast")
            math_sp = out_doc.paragraphs[6]._element.find(qn("w:pPr")).find(qn("w:spacing"))
            self.assertEqual(math_sp.get(qn("w:lineRule")), "atLeast")

    def test_audit_encrypted_docx_hidden_disabled_params_and_pipeline_guards(self):
        with tempfile.TemporaryDirectory() as td:
            # 1) 伪造 OLE2 加密 .docx -> 返回友好中文提示（非 PackageNotFoundError）
            enc_docx = Path(td) / "机密标书.docx"
            enc_docx.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64)
            r_enc = core_word_format.run_word_format(str(enc_docx), {"preset": "tender"})
            self.assertEqual(r_enc["status"], "error")
            self.assertIn("密码保护", r_enc["msg"])

            # 流水线中遇到加密 .docx 报错应携带原文件名而非内部 d.docx
            r_pipe_enc = core_pipeline.run_pipeline(str(enc_docx), ["wordformat"], {"wfmt_preset": "tender"})
            self.assertEqual(r_pipe_enc["status"], "error")
            self.assertIn("机密标书.docx", r_pipe_enc["msg"])
            self.assertNotIn("d.docx", r_pipe_enc["msg"])

            # 2) 未启用的 body/heading 隐藏字段越界不得导致校验失败
            ok_docx = Path(td) / "正常文档.docx"
            d = Document()
            d.add_heading("标题一", level=1)
            d.add_paragraph("正文")
            d.save(str(ok_docx))
            r_hidden = core_word_format.run_word_format(
                str(ok_docx),
                {"preset": "tender", "body": {"enabled": False, "first_line_chars": 99}},
            )
            self.assertEqual(r_hidden["status"], "success", r_hidden)

            # 3) 流水线步骤倒置校验（word2pdf -> wordformat / pdf2img -> wordformat）与 *_已排版 排除
            r_inv1 = core_pipeline.run_pipeline(str(ok_docx), ["word2pdf", "wordformat"])
            self.assertEqual(r_inv1["status"], "error")
            self.assertIn("之前", r_inv1["msg"])

            p_pdf = Path(td) / "p.pdf"
            fp = fitz.open()
            fp.new_page(width=200, height=200)
            fp.save(str(p_pdf))
            fp.close()
            r_inv2 = core_pipeline.run_pipeline(str(p_pdf), ["pdf2img", "wordformat"])
            self.assertEqual(r_inv2["status"], "error")
            self.assertIn("Word 排版规整", r_inv2["msg"])

            # 无效 word_format_config（非字典或全关闭）应在流水线启动前即拦截
            r_bad_cfg = core_pipeline.run_pipeline(str(ok_docx), ["wordformat"], {"word_format_config": "gov"})
            self.assertEqual(r_bad_cfg["status"], "error")
            all_off = {str(i): {"enabled": False} for i in range(1, 7)}
            r_all_off = core_pipeline.run_pipeline(
                str(ok_docx),
                ["wordformat"],
                {"word_format_config": {"headings": all_off, "body": {"enabled": False}, "tables": {"enabled": False}}},
            )
            self.assertEqual(r_all_off["status"], "error")

            # 目录模式包含 正常文档_已排版.docx 时，wordformat 流水线应自动排除
            files_collected, _ = core_pipeline._collect_pipeline_inputs(td, exclude_formatted=True)
            self.assertFalse(any("_已排版" in f.stem for f in files_collected))


if __name__ == "__main__":
    unittest.main()
