# -*- coding: utf-8 -*-
"""
Word 多级标题与正文批量排版规整引擎 (OOXML 底层直写版)
支持：
1. 标题 1 ~ 标题 6 分级设置中文字体 (w:eastAsia)、西文字体 (w:ascii/w:hAnsi/w:cs)、字号（中式字号/磅值）、
   加粗、斜体、颜色、对齐、段前/段后间距与行距，并彻底剥离主题字体/主题色/w14:textFill 覆盖与 run 级残余格式。
2. 完整支持修订插入 (<w:ins>)、内联内容控件 (<w:sdt>)、<w:smartTag>、<w:fldSimple>、<w:hyperlink> 内的文本，
   并保护图片 Drawing、域指令 instrText、书签锚点、批注锚点与目录 (TOC) 段落不被破坏。
3. 同步更新段落标记 pPr/rPr、内置样式定义及仅由单一标题级独占使用的 numbering.xml (含 lvlOverride) 自动编号字体。
4. 可选智能识别手打编号「假标题」并自动补齐 w:outlineLvl 大纲级别（精准排除小数/日期/IP/版本号误判）。
5. 可选规整正文段落（字体/字号/行距/首行缩进字符数，保护列表悬挂缩进与行内图片/公式防裁切）与表格字体。
6. 纯 .docx 无需安装 Office 极速处理；旧版 .doc 经本机 Word COM 安全无弹窗升级为 .docx 后规整，绝不覆盖原文件。
"""

from __future__ import annotations

import copy
import gc
import math
import os
import re
import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Set, Tuple

import bridge
import com_office
from safe_output import new_output_directory, publish_output

try:
    from docx import Document as DocxDocument
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    RT = None

# 中式字号 -> 磅值映射表
CHINESE_FONT_SIZES: Dict[str, float] = {
    "初号": 42.0,
    "小初": 36.0,
    "一号": 26.0,
    "小一": 24.0,
    "二号": 22.0,
    "小二": 18.0,
    "三号": 16.0,
    "小三": 15.0,
    "四号": 14.0,
    "小四": 12.0,
    "五号": 10.5,
    "小五": 9.0,
    "六号": 7.5,
    "小六": 6.5,
    "七号": 5.5,
    "八号": 5.0,
}

_VALID_ALIGNMENTS = {"keep", "left", "center", "right", "both"}
_VALID_LINE_RULES = {"keep", "multiple", "exact", "atleast"}
_VALID_IMG_SCALE_MODES = {"shrink_only", "fit_width"}
_VALID_PAGE_NUM_FMTS = {"none", "x_of_y", "slash", "dash", "plain"}
_VALID_HF_ALIGNS = {"left", "center", "right"}
_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
_HEX_COLOR_RE = re.compile(r"^#?([0-9a-fA-F]{6})$")
_XML_ILLEGAL_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_BLANKBAK_RE = re.compile(r"\.blankbak(?:_\d+)?(?: \(\d+\))?$", re.IGNORECASE)
_FORMATTED_RE = re.compile(r"_已排版(?: \(\d+\))?$", re.IGNORECASE)
_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

# 假标题识别规则（严格限定 1~99 编号段，排除日期 2026.05.01 / IP 192.168.1.1 / 小数 1.5万元 / 版本号 1.2.3.4.5）
_FAKE_SENTENCE_END_RE = re.compile(r"[。！？；，!?;,]$")
_FAKE_H1_RE = re.compile(
    r"^(?:第[一二三四五六七八九十百零\d]+[章篇部]\s*\S|[一二三四五六七八九十]+、\s*\S)"
)
_FAKE_H2_CN_RE = re.compile(
    r"^(?:[（(][一二三四五六七八九十]+[）)]\s*\S|第[一二三四五六七八九十百零\d]+节\s*\S)"
)
# 多级数字编号后紧跟的内容不得是常见计量单位、百分比、日期或范围/端口/路径分隔符
_NON_HEADING_UNIT_RE = re.compile(
    r"^(?:[%％:/\-~—]|(?:万元|亿元|千元|元|万|亿|千|百|mm|cm|dm|km|m|kg|mg|g|ghz|mhz|khz|hz|gb|mb|kb|tb|px|pt|ms|s|米|厘米|毫米|千米|公里|吨|公斤|斤|倍|年|月|日|天|时|分|秒|人|项|家|个|次|份|页|套|台|辆|条|座|栋|层|度|℃)(?![\u4e00-\u9fffA-Za-z0-9]))",
    re.IGNORECASE,
)
_NON_HEADING_UNITS_PREFIX_RE = re.compile(
    r"^(?:[%％:/\-~—]|(?:万元|亿元|千元|元|mm|cm|km|kg|ghz|mhz|khz|hz|gb|mb|kb|tb|米|厘米|毫米|倍|日|年|月))",
    re.IGNORECASE,
)
_FAKE_H4_NUM_RE = re.compile(r"^([1-9]\d?)\.([1-9]\d?)\.([1-9]\d?)\.([1-9]\d?)\.?(\s*)(.*)$")
_FAKE_H3_NUM_RE = re.compile(r"^([1-9]\d?)\.([1-9]\d?)\.([1-9]\d?)\.?(\s*)(.*)$")
_FAKE_H2_NUM_RE = re.compile(r"^([1-9]\d?)\.([1-9]\d?)\.?(\s*)(.*)$")
_FAKE_H3_SINGLE_NUM_RE = re.compile(r"^([1-9]\d?)(?:[、．]|\.(?!\d))\s*(\S.*)$")
_FAKE_H4_PAREN_RE = re.compile(r"^[（(][1-9]\d?[）)]\s*\S")


def _make_heading_rule(
    cn_font: str,
    en_font: str,
    size_pt: float,
    bold: bool = True,
    italic: bool = False,
    color: str = "#000000",
    align: str = "left",
    space_before: float = 6.0,
    space_after: float = 4.0,
    enabled: bool = True,
) -> Dict[str, Any]:
    return {
        "enabled": enabled,
        "cn_font": cn_font,
        "en_font": en_font,
        "size_pt": size_pt,
        "bold": bold,
        "italic": italic,
        "color": color,
        "align": align,
        "space_before": space_before,
        "space_after": space_after,
    }


WORD_FORMAT_PRESETS: Dict[str, Dict[str, Any]] = {
    "tender": {
        "label": "招投标书规范",
        "line_rule": "multiple",
        "line_value": 1.5,
        "headings": {
            "1": _make_heading_rule("黑体", "Times New Roman", 16.0, True, False, "#000000", "left", 12.0, 6.0),
            "2": _make_heading_rule("黑体", "Times New Roman", 14.0, True, False, "#000000", "left", 10.0, 4.0),
            "3": _make_heading_rule("黑体", "Times New Roman", 12.0, True, False, "#000000", "left", 6.0, 4.0),
            "4": _make_heading_rule("楷体", "Times New Roman", 12.0, True, False, "#000000", "left", 4.0, 2.0),
            "5": _make_heading_rule("宋体", "Times New Roman", 12.0, True, False, "#000000", "left", 2.0, 2.0),
            "6": _make_heading_rule("宋体", "Times New Roman", 12.0, False, False, "#000000", "left", 2.0, 2.0),
        },
        "body": {
            "enabled": False,
            "cn_font": "宋体",
            "en_font": "Times New Roman",
            "size_pt": 12.0,
            "bold": False,
            "italic": False,
            "color": "#000000",
            "align": "both",
            "first_line_chars": 2.0,
            "line_rule": "multiple",
            "line_value": 1.5,
            "space_before": 0.0,
            "space_after": 0.0,
        },
        "tables": {
            "enabled": False,
            "cn_font": "宋体",
            "en_font": "Times New Roman",
            "size_pt": 10.5,
            "color": "#000000",
            "bold_header": True,
        },
    },
    "gov": {
        "label": "国标公文 GB/T 9704",
        "line_rule": "exact",
        "line_value": 28.0,
        "headings": {
            "1": _make_heading_rule("黑体", "Times New Roman", 16.0, False, False, "#000000", "left", 0.0, 0.0),
            "2": _make_heading_rule("楷体_GB2312", "Times New Roman", 16.0, False, False, "#000000", "left", 0.0, 0.0),
            "3": _make_heading_rule("仿宋_GB2312", "Times New Roman", 16.0, True, False, "#000000", "left", 0.0, 0.0),
            "4": _make_heading_rule("仿宋_GB2312", "Times New Roman", 16.0, False, False, "#000000", "left", 0.0, 0.0),
            "5": _make_heading_rule("仿宋_GB2312", "Times New Roman", 16.0, False, False, "#000000", "left", 0.0, 0.0),
            "6": _make_heading_rule("仿宋_GB2312", "Times New Roman", 16.0, False, False, "#000000", "left", 0.0, 0.0),
        },
        "body": {
            "enabled": False,
            "cn_font": "仿宋_GB2312",
            "en_font": "Times New Roman",
            "size_pt": 16.0,
            "bold": False,
            "italic": False,
            "color": "#000000",
            "align": "both",
            "first_line_chars": 2.0,
            "line_rule": "exact",
            "line_value": 28.0,
            "space_before": 0.0,
            "space_after": 0.0,
        },
        "tables": {
            "enabled": False,
            "cn_font": "仿宋_GB2312",
            "en_font": "Times New Roman",
            "size_pt": 12.0,
            "color": "#000000",
            "bold_header": True,
        },
    },
    "report": {
        "label": "现代技术报告",
        "line_rule": "multiple",
        "line_value": 1.35,
        "headings": {
            "1": _make_heading_rule("微软雅黑", "Arial", 18.0, True, False, "#1e293b", "left", 14.0, 6.0),
            "2": _make_heading_rule("微软雅黑", "Arial", 14.0, True, False, "#1e293b", "left", 10.0, 4.0),
            "3": _make_heading_rule("微软雅黑", "Arial", 12.0, True, False, "#334155", "left", 6.0, 3.0),
            "4": _make_heading_rule("微软雅黑", "Arial", 10.5, True, False, "#334155", "left", 4.0, 2.0),
            "5": _make_heading_rule("微软雅黑", "Arial", 10.5, True, False, "#334155", "left", 2.0, 2.0),
            "6": _make_heading_rule("微软雅黑", "Arial", 10.5, False, False, "#334155", "left", 2.0, 2.0),
        },
        "body": {
            "enabled": False,
            "cn_font": "微软雅黑",
            "en_font": "Arial",
            "size_pt": 10.5,
            "bold": False,
            "italic": False,
            "color": "#1f2937",
            "align": "both",
            "first_line_chars": 0.0,
            "line_rule": "multiple",
            "line_value": 1.35,
            "space_before": 0.0,
            "space_after": 4.0,
        },
        "tables": {
            "enabled": False,
            "cn_font": "微软雅黑",
            "en_font": "Arial",
            "size_pt": 9.0,
            "color": "#1f2937",
            "bold_header": True,
        },
    },
}


def _natural_key(name: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def _parse_bool(val: Any, default: bool) -> bool:
    if val is None:
        return default
    if isinstance(val, bool):
        return val
    if isinstance(val, float):
        if not math.isfinite(val):
            return default
        return bool(val)
    if isinstance(val, int):
        return bool(val)
    s = str(val).strip().lower()
    if not s:
        return default
    if s in ("0", "false", "no", "off", "n"):
        return False
    if s in ("1", "true", "yes", "on", "y"):
        return True
    return default


def _parse_font_name(val: Any, default: str, field_label: str) -> str:
    if val is None:
        return default
    s = str(val).strip()
    if not s:
        return default
    if _XML_ILLEGAL_CHAR_RE.search(s):
        raise ValueError(f"{field_label}包含非法控制字符")
    return s


def _parse_font_size(val: Any, default: float) -> float:
    if val is None:
        return default
    if isinstance(val, bool):
        raise ValueError("字号必须是有效数字或中式字号名称")
    if isinstance(val, str):
        s = val.strip()
        if not s:
            return default
        if s in CHINESE_FONT_SIZES:
            return CHINESE_FONT_SIZES[s]
        s_clean = re.sub(r"(?i)(pt|磅)$", "", s).strip()
        if s_clean in CHINESE_FONT_SIZES:
            return CHINESE_FONT_SIZES[s_clean]
        val = s_clean
    try:
        num = float(val)
    except (TypeError, ValueError, OverflowError) as exc:
        raise ValueError(f"无效的字号值: {val}") from exc
    if not math.isfinite(num) or not (5.0 <= num <= 96.0):
        raise ValueError("字号必须在 5 ~ 96 磅之间")
    return round(num, 2)


def _parse_non_neg_float(val: Any, default: float, max_val: float, field_label: str) -> float:
    if val is None:
        return default
    if isinstance(val, bool):
        raise ValueError(f"{field_label}必须是有效数字")
    if isinstance(val, str) and not val.strip():
        return default
    try:
        num = float(val)
    except (TypeError, ValueError, OverflowError) as exc:
        raise ValueError(f"{field_label}格式无效") from exc
    if not math.isfinite(num) or not (0.0 <= num <= max_val):
        raise ValueError(f"{field_label}必须在 0 ~ {max_val:g} 之间")
    return round(num, 2)


def _parse_color_hex(val: Any, default: str = "000000") -> str:
    if val is None or not str(val).strip():
        return default.lstrip("#").upper()
    s = str(val).strip()
    m = _HEX_COLOR_RE.fullmatch(s)
    if not m:
        raise ValueError(f"无效的字体颜色十六进制值: {val}")
    return m.group(1).upper()


def _normalize_config(config: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    raw = config if isinstance(config, dict) else {}
    preset_key = str(raw.get("preset") or "tender").strip().lower()
    if preset_key not in WORD_FORMAT_PRESETS:
        preset_key = "tender"
    base = copy.deepcopy(WORD_FORMAT_PRESETS[preset_key])

    line_rule = str(raw.get("line_rule") or base["line_rule"]).strip().lower()
    if line_rule not in _VALID_LINE_RULES:
        line_rule = base["line_rule"]
    if line_rule in ("exact", "atleast"):
        line_value = _parse_non_neg_float(
            raw.get("line_value"),
            base["line_value"] if base["line_rule"] in ("exact", "atleast") else 28.0,
            200.0,
            "固定行距",
        )
        if line_value < 8.0:
            raise ValueError("固定行距必须在 8 ~ 200 磅之间")
    elif line_rule == "multiple":
        line_value = _parse_non_neg_float(
            raw.get("line_value"),
            base["line_value"] if base["line_rule"] == "multiple" else 1.5,
            5.0,
            "多倍行距",
        )
        if line_value < 0.8:
            raise ValueError("多倍行距必须在 0.8 ~ 5.0 倍之间")
    else:
        line_value = 0.0

    raw_headings = raw.get("headings") if isinstance(raw.get("headings"), dict) else {}
    headings: Dict[int, Dict[str, Any]] = {}
    for lvl in range(1, 7):
        base_h = base["headings"][str(lvl)]
        uh = raw_headings.get(str(lvl)) or raw_headings.get(lvl)
        uh = uh if isinstance(uh, dict) else {}
        h_enabled = _parse_bool(uh.get("enabled"), base_h["enabled"])
        if not h_enabled:
            headings[lvl] = {
                "enabled": False,
                "cn_font": base_h["cn_font"],
                "en_font": base_h["en_font"],
                "size_pt": base_h["size_pt"],
                "bold": base_h["bold"],
                "italic": base_h["italic"],
                "color": base_h["color"].lstrip("#").upper(),
                "align": base_h["align"],
                "space_before": base_h["space_before"],
                "space_after": base_h["space_after"],
            }
            continue
        align = str(uh.get("align") or base_h["align"]).strip().lower()
        if align not in _VALID_ALIGNMENTS:
            align = base_h["align"]
        headings[lvl] = {
            "enabled": True,
            "cn_font": _parse_font_name(uh.get("cn_font"), base_h["cn_font"], f"标题{lvl}中文字体"),
            "en_font": _parse_font_name(uh.get("en_font"), base_h["en_font"], f"标题{lvl}西文字体"),
            "size_pt": _parse_font_size(uh.get("size_pt"), base_h["size_pt"]),
            "bold": _parse_bool(uh.get("bold"), base_h["bold"]),
            "italic": _parse_bool(uh.get("italic"), base_h["italic"]),
            "color": _parse_color_hex(uh.get("color"), base_h["color"]),
            "align": align,
            "space_before": _parse_non_neg_float(uh.get("space_before"), base_h["space_before"], 120.0, f"标题{lvl}段前间距"),
            "space_after": _parse_non_neg_float(uh.get("space_after"), base_h["space_after"], 120.0, f"标题{lvl}段后间距"),
        }

    raw_body = raw.get("body") if isinstance(raw.get("body"), dict) else {}
    base_b = base["body"]
    body_enabled = _parse_bool(raw_body.get("enabled"), _parse_bool(raw.get("format_body"), base_b["enabled"]))
    if not body_enabled:
        body_cfg = {
            "enabled": False,
            "cn_font": base_b["cn_font"],
            "en_font": base_b["en_font"],
            "size_pt": base_b["size_pt"],
            "bold": base_b["bold"],
            "italic": base_b["italic"],
            "color": base_b["color"].lstrip("#").upper(),
            "align": base_b["align"],
            "first_line_chars": base_b["first_line_chars"],
            "line_rule": base_b["line_rule"],
            "line_value": base_b["line_value"],
            "space_before": base_b["space_before"],
            "space_after": base_b["space_after"],
        }
    else:
        b_align = str(raw_body.get("align") or base_b["align"]).strip().lower()
        if b_align not in _VALID_ALIGNMENTS:
            b_align = base_b["align"]
        b_line_rule = str(raw_body.get("line_rule") or base_b["line_rule"]).strip().lower()
        if b_line_rule not in _VALID_LINE_RULES:
            b_line_rule = base_b["line_rule"]
        if b_line_rule in ("exact", "atleast"):
            b_line_val = _parse_non_neg_float(
                raw_body.get("line_value"),
                base_b["line_value"] if base_b["line_rule"] in ("exact", "atleast") else 28.0,
                200.0,
                "正文固定行距",
            )
            if b_line_val < 8.0:
                raise ValueError("正文固定行距必须在 8 ~ 200 磅之间")
        elif b_line_rule == "multiple":
            b_line_val = _parse_non_neg_float(
                raw_body.get("line_value"),
                base_b["line_value"] if base_b["line_rule"] == "multiple" else 1.5,
                5.0,
                "正文多倍行距",
            )
            if b_line_val < 0.8:
                raise ValueError("正文多倍行距必须在 0.8 ~ 5.0 倍之间")
        else:
            b_line_val = 0.0

        body_cfg = {
            "enabled": True,
            "cn_font": _parse_font_name(raw_body.get("cn_font"), base_b["cn_font"], "正文中文字体"),
            "en_font": _parse_font_name(raw_body.get("en_font"), base_b["en_font"], "正文西文字体"),
            "size_pt": _parse_font_size(raw_body.get("size_pt"), base_b["size_pt"]),
            "bold": _parse_bool(raw_body.get("bold"), base_b["bold"]),
            "italic": _parse_bool(raw_body.get("italic"), base_b["italic"]),
            "color": _parse_color_hex(raw_body.get("color"), base_b["color"]),
            "align": b_align,
            "first_line_chars": _parse_non_neg_float(raw_body.get("first_line_chars"), base_b["first_line_chars"], 10.0, "首行缩进字符数"),
            "line_rule": b_line_rule,
            "line_value": b_line_val,
            "space_before": _parse_non_neg_float(raw_body.get("space_before"), base_b["space_before"], 120.0, "正文段前间距"),
            "space_after": _parse_non_neg_float(raw_body.get("space_after"), base_b["space_after"], 120.0, "正文段后间距"),
        }

    raw_tbl = raw.get("tables") if isinstance(raw.get("tables"), dict) else {}
    base_t = base["tables"]
    tbl_enabled = _parse_bool(raw_tbl.get("enabled"), _parse_bool(raw.get("format_tables"), base_t["enabled"]))
    if not tbl_enabled:
        tables_cfg = {
            "enabled": False,
            "cn_font": base_t["cn_font"],
            "en_font": base_t["en_font"],
            "size_pt": base_t["size_pt"],
            "color": base_t["color"].lstrip("#").upper(),
            "bold_header": base_t["bold_header"],
            "repeat_header": False,
            "prevent_row_split": False,
            "autofit_width": False,
        }
    else:
        tables_cfg = {
            "enabled": True,
            "cn_font": _parse_font_name(raw_tbl.get("cn_font"), base_t["cn_font"], "表格中文字体"),
            "en_font": _parse_font_name(raw_tbl.get("en_font"), base_t["en_font"], "表格西文字体"),
            "size_pt": _parse_font_size(raw_tbl.get("size_pt"), base_t["size_pt"]),
            "color": _parse_color_hex(raw_tbl.get("color"), base_t["color"]),
            "bold_header": _parse_bool(raw_tbl.get("bold_header"), base_t["bold_header"]),
            "repeat_header": _parse_bool(raw_tbl.get("repeat_header"), False),
            "prevent_row_split": _parse_bool(raw_tbl.get("prevent_row_split"), False),
            "autofit_width": _parse_bool(raw_tbl.get("autofit_width"), False),
        }

    raw_img = raw.get("images") if isinstance(raw.get("images"), dict) else {}
    img_enabled = _parse_bool(raw_img.get("enabled"), False)
    if not img_enabled:
        images_cfg = {
            "enabled": False,
            "max_width_pct": 88.0,
            "scale_mode": "shrink_only",
            "center_align": True,
        }
    else:
        max_w_pct = _parse_non_neg_float(raw_img.get("max_width_pct"), 88.0, 100.0, "图片最大版心占比")
        if max_w_pct < 20.0:
            raise ValueError("图片最大版心占比必须在 20% ~ 100% 之间")
        scale_mode = str(raw_img.get("scale_mode") or "shrink_only").strip().lower()
        if scale_mode not in _VALID_IMG_SCALE_MODES:
            scale_mode = "shrink_only"
        images_cfg = {
            "enabled": True,
            "max_width_pct": max_w_pct,
            "scale_mode": scale_mode,
            "center_align": _parse_bool(raw_img.get("center_align"), True),
        }

    raw_hf = raw.get("header_footer") if isinstance(raw.get("header_footer"), dict) else {}
    hf_enabled = _parse_bool(raw_hf.get("enabled"), False)
    if not hf_enabled:
        hf_cfg = {
            "enabled": False,
            "header_text": "",
            "header_align": "center",
            "page_number_format": "none",
            "skip_first_page": True,
        }
    else:
        hdr_text = str(raw_hf.get("header_text") or "").strip()
        if _XML_ILLEGAL_CHAR_RE.search(hdr_text):
            raise ValueError("页眉文字包含非法控制字符")
        hdr_align = str(raw_hf.get("header_align") or "center").strip().lower()
        if hdr_align not in _VALID_HF_ALIGNS:
            hdr_align = "center"
        pn_fmt = str(raw_hf.get("page_number_format") or "x_of_y").strip().lower()
        if pn_fmt not in _VALID_PAGE_NUM_FMTS:
            pn_fmt = "x_of_y"
        if not hdr_text and pn_fmt == "none":
            raise ValueError("启用页眉页码规范时，请填写页眉文字或选择页脚页码样式")
        hf_cfg = {
            "enabled": True,
            "header_text": hdr_text,
            "header_align": hdr_align,
            "page_number_format": pn_fmt,
            "skip_first_page": _parse_bool(raw_hf.get("skip_first_page"), True),
        }

    return {
        "preset": preset_key,
        "line_rule": line_rule,
        "line_value": line_value,
        "headings": headings,
        "body": body_cfg,
        "tables": tables_cfg,
        "images": images_cfg,
        "header_footer": hf_cfg,
        "detect_fake_headings": _parse_bool(raw.get("detect_fake_headings"), False),
        "promote_fake_outline": _parse_bool(raw.get("promote_fake_outline"), True),
        "sync_numbering": _parse_bool(raw.get("sync_numbering"), True),
        "clear_heading_indent": _parse_bool(raw.get("clear_heading_indent"), True),
        "update_fields": _parse_bool(raw.get("update_fields"), False),
    }


def _open_docx_document(path: Path):
    """打开 .docx 前先区分加密/OLE2 与损坏文件，避免底层抛出晦涩的 PackageNotFoundError。"""
    if not zipfile.is_zipfile(str(path)):
        try:
            with open(path, "rb") as f:
                head = f.read(8)
        except OSError as exc:
            raise ValueError(f"无法读取文件 {path.name}: {exc}") from exc
        if head.startswith(_OLE2_MAGIC):
            raise ValueError("该 .docx 文件已加密（受密码保护）或实际为旧版 .doc 格式，请先解除密码或另存为标准 .docx 后重试")
        raise ValueError("无效或已损坏的 .docx 文档，无法解析")
    try:
        return DocxDocument(str(path))
    except Exception as exc:
        raise ValueError(f"解析 .docx 文档失败: {exc}") from exc


# 内联容器遍历（覆盖修订插入 w:ins、内联内容控件 w:sdt、w:smartTag、w:fldSimple、w:hyperlink 等）
_INLINE_WRAPPER_TAGS = (
    {
        qn("w:hyperlink"),
        qn("w:ins"),
        qn("w:moveTo"),
        qn("w:smartTag"),
        qn("w:fldSimple"),
        qn("w:customXml"),
    }
    if DOCX_AVAILABLE
    else set()
)
_INLINE_SKIP_TAGS = (
    {
        qn("w:drawing"),
        qn("w:pict"),
        qn("w:object"),
        qn("w:del"),
        qn("w:moveFrom"),
        qn("w:pPr"),
    }
    if DOCX_AVAILABLE
    else set()
)
_MC_FALLBACK_TAG = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
_W14_NS_PREFIX = "{http://schemas.microsoft.com/office/word/2010/wordml}"
_W15_NS_PREFIX = "{http://schemas.microsoft.com/office/word/2012/wordml}"
_W14_TEXTFILL_TAG = f"{_W14_NS_PREFIX}textFill"


def _iter_inline_runs(container_el, depth: int = 0) -> Iterable[Any]:
    """安全遍历段落内所有可见文本载体 <w:r>，递归进入 w:ins / w:sdtContent / w:hyperlink 等内联容器，避开图片与删除修订。"""
    if depth > 12:
        return
    r_tag = qn("w:r")
    sdt_tag = qn("w:sdt")
    sdt_content_tag = qn("w:sdtContent")
    for child in list(container_el):
        tag = child.tag
        if tag == r_tag:
            yield child
        elif tag in _INLINE_SKIP_TAGS or tag == _MC_FALLBACK_TAG:
            continue
        elif tag == sdt_tag:
            sc = child.find(sdt_content_tag)
            if sc is not None:
                yield from _iter_inline_runs(sc, depth + 1)
        elif tag in _INLINE_WRAPPER_TAGS:
            yield from _iter_inline_runs(child, depth + 1)


def _extract_visible_para_text(p_el) -> str:
    """提取段落可见文本（包含 <w:ins> / <w:sdt> / <w:smartTag> / <w:fldSimple> 内的文本，忽略域指令与删除修订）。"""
    parts: List[str] = []
    t_tag = qn("w:t")
    instr_tag = qn("w:instrText")
    for r_el in _iter_inline_runs(p_el):
        if r_el.find(instr_tag) is not None:
            continue
        for t_el in r_el.findall(t_tag):
            if t_el.text:
                parts.append(t_el.text)
    return "".join(parts)


def _compute_toc_paragraph_set(paragraphs: Sequence[Any]) -> Set[Any]:
    """
    结合样式名、复杂域状态机（fldChar begin/separate/end，跨 run 拼接 instrText）与 PAGEREF _Toc 精准判定目录段落，
    避免把正文中的普通页码交叉引用（PAGEREF _Ref...）误判为目录而漏排版。
    """
    toc_els: Set[Any] = set()
    field_stack: List[Dict[str, Any]] = []  # [{"instr": str, "in_instr": bool, "is_toc": bool}]

    for para in paragraphs:
        p_el = para._element
        is_toc = False

        # 1) 样式名（TOC 1~9 / 目录 1~9）
        st_name = (para.style.name or "").strip().lower() if para.style else ""
        if st_name.startswith("toc") or st_name.startswith("目录"):
            is_toc = True

        # 2) 处于跨段落活跃 TOC 复杂域内
        if any(f["is_toc"] for f in field_stack):
            is_toc = True

        # 3) 扫描本段内所有 fldSimple 与 fldChar/instrText（支持被拆分到多个 run 的 TOC 指令）
        for fs in p_el.iter(qn("w:fldSimple")):
            instr_attr = (fs.get(qn("w:instr")) or "").strip().upper()
            if instr_attr.startswith("TOC") or "PAGEREF _TOC" in instr_attr:
                is_toc = True

        for r_el in _iter_inline_runs(p_el):
            for node in list(r_el):
                if node.tag == qn("w:fldChar"):
                    ftype = (node.get(qn("w:fldCharType")) or "").strip().lower()
                    if ftype == "begin":
                        field_stack.append({"instr": "", "in_instr": True, "is_toc": False})
                    elif ftype == "separate":
                        if field_stack:
                            top = field_stack[-1]
                            top["in_instr"] = False
                            inst_u = top["instr"].strip().upper()
                            if re.match(r"^TOC(?:\s|$)", inst_u) or re.search(r"\bPAGEREF\s+_TOC", inst_u):
                                top["is_toc"] = True
                                is_toc = True
                    elif ftype == "end":
                        if field_stack:
                            popped = field_stack.pop()
                            if popped["is_toc"]:
                                is_toc = True
                elif node.tag == qn("w:instrText"):
                    chunk = node.text or ""
                    if field_stack and field_stack[-1]["in_instr"]:
                        field_stack[-1]["instr"] += chunk
                        inst_u = field_stack[-1]["instr"].strip().upper()
                        if re.match(r"^TOC(?:\s|$)", inst_u) or re.search(r"\bPAGEREF\s+_TOC", inst_u):
                            field_stack[-1]["is_toc"] = True
                            is_toc = True
                    else:
                        inst_u = chunk.strip().upper()
                        if re.match(r"^TOC(?:\s|$)", inst_u) or re.search(r"\bPAGEREF\s+_TOC", inst_u):
                            is_toc = True

        if is_toc:
            toc_els.add(p_el)

    return toc_els


def _paragraph_has_visual_object(para) -> bool:
    p_el = para._element
    for tag in ("w:drawing", "w:pict", "w:object", "m:oMath", "m:oMathPara"):
        if p_el.find(f".//{qn(tag)}") is not None:
            return True
    return False


def _style_is_bold(style) -> Optional[bool]:
    seen_els = set()
    cur = style
    while cur is not None:
        st_el = getattr(cur, "_element", None)
        if st_el is None or st_el in seen_els:
            break
        seen_els.add(st_el)
        rPr = st_el.find(qn("w:rPr"))
        if rPr is not None:
            b = rPr.find(qn("w:b"))
            if b is not None:
                val = (b.get(qn("w:val")) or "").strip().lower()
                return val not in ("0", "false", "off")
        cur = getattr(cur, "base_style", None)
    return None


def _paragraph_is_mostly_bold(para) -> bool:
    style_bold = _style_is_bold(para.style) is True
    total_chars = 0
    bold_chars = 0
    t_tag = qn("w:t")
    instr_tag = qn("w:instrText")
    for r_el in _iter_inline_runs(para._element):
        if r_el.find(instr_tag) is not None:
            continue
        t = "".join((x.text or "") for x in r_el.findall(t_tag)).strip()
        if not t:
            continue
        n = len(t)
        total_chars += n
        rPr = r_el.find(qn("w:rPr"))
        b_el = rPr.find(qn("w:b")) if rPr is not None else None
        if b_el is not None:
            val = (b_el.get(qn("w:val")) or "").strip().lower()
            is_b = val not in ("0", "false", "off")
        else:
            is_b = style_bold
        if is_b:
            bold_chars += n
    return total_chars > 0 and (bold_chars / total_chars) >= 0.7


def _get_true_outline_level(para, toc_els: Optional[Set[Any]] = None) -> Optional[int]:
    """
    精确提取段落真实大纲级别（1~9；返回 7~9 以便上层区分高阶标题而不误当正文/假标题）。
    使用底层 XML 元素对象作为已访问集合，避免 python-docx 样式包装对象内存地址复用截断 3+ 级继承链。
    """
    p_el = para._element
    if toc_els is not None and p_el in toc_els:
        return None

    # 1) 段落级显式 w:outlineLvl 最高优先级（0..8 -> 1..9；>=9 表示强制正文）
    pPr = p_el.find(qn("w:pPr"))
    if pPr is not None:
        ol = pPr.find(qn("w:outlineLvl"))
        if ol is not None:
            val_str = ol.get(qn("w:val"))
            if val_str is not None:
                try:
                    raw_val = int(val_str)
                    if 0 <= raw_val <= 8:
                        return raw_val + 1
                    return None
                except ValueError:
                    pass

    # 2) 遍历样式继承链（同时检查样式名 Heading 1~9 / 标题 1~9 与样式 pPr/w:outlineLvl）
    seen_style_els = set()
    cur_style = para.style
    while cur_style is not None:
        st_el = getattr(cur_style, "_element", None)
        if st_el is None or st_el in seen_style_els:
            break
        seen_style_els.add(st_el)

        st_pPr = st_el.find(qn("w:pPr"))
        if st_pPr is not None:
            ol = st_pPr.find(qn("w:outlineLvl"))
            if ol is not None:
                val_str = ol.get(qn("w:val"))
                if val_str is not None:
                    try:
                        raw_val = int(val_str)
                        if 0 <= raw_val <= 8:
                            return raw_val + 1
                        return None
                    except ValueError:
                        pass

        s_name = (getattr(cur_style, "name", "") or "").replace(" ", "")
        m = re.fullmatch(r"(?:Heading|标题)([1-9])", s_name, re.IGNORECASE)
        if m:
            return int(m.group(1))

        cur_style = getattr(cur_style, "base_style", None)

    return None


def _is_valid_dotted_heading_tail(spaces: str, rest: str) -> bool:
    """校验多级数字编号（如 1.1 / 1.1.1 / 1.1.1.1）后的正文是否像真实标题而非小数/日期/IP/版本。"""
    tail = (rest or "").strip()
    if not tail:
        return False
    # 紧跟数字或点号（如 1.2.3.4.5 版本号或 1.100 扩展小数）直接排除
    if tail[0].isdigit() or tail[0] == ".":
        return False
    # 紧跟常见单位、百分号、端口/路径/日期符号（如 1.5万元 / 99.9% / 192.168.1.1:8080 / 2026.05.01日）排除
    if not spaces and _NON_HEADING_UNITS_PREFIX_RE.match(tail):
        return False
    if _NON_HEADING_UNIT_RE.match(tail):
        return False
    return True


def _detect_fake_heading_level(para, toc_els: Optional[Set[Any]] = None) -> Optional[int]:
    """保守启发式识别未设置大纲样式的手打编号假标题（仅限 1~4 级短无句末标点段落，严防日期/小数/IP 误判）。"""
    p_el = para._element
    if (toc_els is not None and p_el in toc_els) or _paragraph_has_visual_object(para):
        return None
    text = re.sub(r"\s+", " ", _extract_visible_para_text(p_el).strip())
    if not text or len(text) > 55:
        return None
    if _FAKE_SENTENCE_END_RE.search(text):
        return None

    # 1) 多段数字编号：从 4 级到 2 级依次匹配，数字段限定 1~99 且无前导 0
    m4 = _FAKE_H4_NUM_RE.match(text)
    if m4 and _is_valid_dotted_heading_tail(m4.group(5), m4.group(6)):
        return 4
    m3 = _FAKE_H3_NUM_RE.match(text)
    if m3 and _is_valid_dotted_heading_tail(m3.group(4), m3.group(5)):
        return 3
    m2 = _FAKE_H2_NUM_RE.match(text)
    if m2 and _is_valid_dotted_heading_tail(m2.group(3), m2.group(4)):
        return 2

    # 2) 中文章节与大序号
    if _FAKE_H1_RE.match(text):
        return 1
    if _FAKE_H2_CN_RE.match(text):
        return 2

    # 3) 单级数字序号（`1. xxx` / `（1）xxx`）仅在较短且加粗时认定，避免误伤普通编号列表
    is_bold = _paragraph_is_mostly_bold(para)
    m_single = _FAKE_H3_SINGLE_NUM_RE.match(text)
    if m_single and len(text) <= 32 and is_bold and not _NON_HEADING_UNIT_RE.match(m_single.group(2)):
        return 3
    if _FAKE_H4_PAREN_RE.match(text) and len(text) <= 32 and is_bold:
        return 4
    return None


_PPR_ORDER = [
    "w:pStyle",
    "w:keepNext",
    "w:keepLines",
    "w:pageBreakBefore",
    "w:framePr",
    "w:widowControl",
    "w:numPr",
    "w:suppressLineNumbers",
    "w:pBdr",
    "w:shd",
    "w:tabs",
    "w:suppressAutoHyphens",
    "w:kinsoku",
    "w:wordWrap",
    "w:overflowPunct",
    "w:topLinePunct",
    "w:autoSpaceDE",
    "w:autoSpaceDN",
    "w:bidi",
    "w:adjustRightInd",
    "w:snapToGrid",
    "w:spacing",
    "w:ind",
    "w:contextualSpacing",
    "w:mirrorIndents",
    "w:suppressOverlap",
    "w:jc",
    "w:textDirection",
    "w:textAlignment",
    "w:textboxTightWrap",
    "w:outlineLvl",
    "w:divId",
    "w:cnfStyle",
    "w:rPr",
    "w:sectPr",
    "w:pPrChange",
]

_RPR_ORDER = [
    "w:ins",
    "w:del",
    "w:moveFrom",
    "w:moveTo",
    "w:rStyle",
    "w:rFonts",
    "w:b",
    "w:bCs",
    "w:i",
    "w:iCs",
    "w:caps",
    "w:smallCaps",
    "w:strike",
    "w:dstrike",
    "w:outline",
    "w:shadow",
    "w:emboss",
    "w:imprint",
    "w:noProof",
    "w:snapToGrid",
    "w:vanish",
    "w:webHidden",
    "w:color",
    "w:spacing",
    "w:w",
    "w:kern",
    "w:position",
    "w:sz",
    "w:szCs",
    "w:highlight",
    "w:u",
    "w:effect",
    "w:bdr",
    "w:shd",
    "w:fitText",
    "w:vertAlign",
    "w:rtl",
    "w:cs",
    "w:em",
    "w:lang",
    "w:eastAsianLayout",
    "w:specVanish",
    "w:oMath",
    "w:rPrChange",
]

_STYLE_ORDER = [
    "w:name",
    "w:aliases",
    "w:basedOn",
    "w:next",
    "w:link",
    "w:autoRedefine",
    "w:hidden",
    "w:uiPriority",
    "w:semiHidden",
    "w:unhideWhenUsed",
    "w:qFormat",
    "w:locked",
    "w:personal",
    "w:personalCompose",
    "w:personalReply",
    "w:rsid",
    "w:pPr",
    "w:rPr",
    "w:tblPr",
    "w:trPr",
    "w:tcPr",
    "w:tblStylePr",
]

_TBLPR_ORDER = [
    "w:tblStyle",
    "w:tblpPr",
    "w:tblOverlap",
    "w:bidiVisual",
    "w:tblStyleRowBandSize",
    "w:tblStyleColBandSize",
    "w:tblW",
    "w:jc",
    "w:tblCellSpacing",
    "w:tblInd",
    "w:tblBorders",
    "w:shd",
    "w:tblLayout",
    "w:tblCellMar",
    "w:tblLook",
    "w:tblCaption",
    "w:tblDescription",
    "w:tblPrChange",
]

_TRPR_ORDER = [
    "w:cnfStyle",
    "w:divId",
    "w:gridBefore",
    "w:gridAfter",
    "w:wBefore",
    "w:wAfter",
    "w:cantSplit",
    "w:trHeight",
    "w:tblHeader",
    "w:tblCellSpacing",
    "w:jc",
    "w:hidden",
    "w:ins",
    "w:del",
    "w:trPrChange",
]

_PBDR_ORDER = [
    "w:top",
    "w:left",
    "w:bottom",
    "w:right",
    "w:between",
    "w:bar",
]

_PPR_RANK = {qn(t): i for i, t in enumerate(_PPR_ORDER)} if DOCX_AVAILABLE else {}
_RPR_RANK = {qn(t): i for i, t in enumerate(_RPR_ORDER)} if DOCX_AVAILABLE else {}
_STYLE_RANK = {qn(t): i for i, t in enumerate(_STYLE_ORDER)} if DOCX_AVAILABLE else {}
_TBLPR_RANK = {qn(t): i for i, t in enumerate(_TBLPR_ORDER)} if DOCX_AVAILABLE else {}
_TRPR_RANK = {qn(t): i for i, t in enumerate(_TRPR_ORDER)} if DOCX_AVAILABLE else {}
_PBDR_RANK = {qn(t): i for i, t in enumerate(_PBDR_ORDER)} if DOCX_AVAILABLE else {}


def _get_or_create_child(parent, tag_name: str, insert_first: bool = False, rank_map: Optional[Dict[str, int]] = None):
    qtag = qn(tag_name)
    child = parent.find(qtag)
    if child is not None:
        return child
    child = OxmlElement(tag_name)
    if rank_map and qtag in rank_map:
        target_rank = rank_map[qtag]
        is_rpr_map = rank_map is _RPR_RANK
        for idx, existing in enumerate(list(parent)):
            ex_rank = rank_map.get(existing.tag)
            if ex_rank is not None and ex_rank > target_rank:
                parent.insert(idx, child)
                return child
            # 在 <w:rPr> 中，标准 ECMA-376 子元素必须排在 w14:/w15: 扩展元素之前
            if is_rpr_map and ex_rank is None and (
                existing.tag.startswith(_W14_NS_PREFIX) or existing.tag.startswith(_W15_NS_PREFIX)
            ):
                parent.insert(idx, child)
                return child
        parent.append(child)
        return child
    if insert_first:
        parent.insert(0, child)
    else:
        parent.append(child)
    return child


def _apply_rpr_style(
    rPr,
    cn_font: str,
    en_font: str,
    size_pt: float,
    bold: Optional[bool],
    italic: Optional[bool],
    color_hex: str,
) -> None:
    """直接写入底层 OOXML <w:rPr>（严格遵循 ECMA-376 子元素顺序），清除主题字体/主题色及 w14:textFill 覆盖。"""
    # 移除 Word 2010+ 渐变/艺术字填充，防止覆盖 w:color
    for tf in list(rPr.findall(_W14_TEXTFILL_TAG)):
        rPr.remove(tf)

    rFonts = _get_or_create_child(rPr, "w:rFonts", rank_map=_RPR_RANK)
    for theme_attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        attr_q = qn(theme_attr)
        if attr_q in rFonts.attrib:
            del rFonts.attrib[attr_q]
    hint_q = qn("w:hint")
    if rFonts.get(hint_q) == "cs":
        del rFonts.attrib[hint_q]
    rFonts.set(qn("w:eastAsia"), cn_font)
    rFonts.set(qn("w:ascii"), en_font)
    rFonts.set(qn("w:hAnsi"), en_font)
    rFonts.set(qn("w:cs"), en_font)

    half_pt = str(int(round(size_pt * 2.0)))
    sz = _get_or_create_child(rPr, "w:sz", rank_map=_RPR_RANK)
    sz.set(qn("w:val"), half_pt)
    szCs = _get_or_create_child(rPr, "w:szCs", rank_map=_RPR_RANK)
    szCs.set(qn("w:val"), half_pt)

    if bold is not None:
        b = _get_or_create_child(rPr, "w:b", rank_map=_RPR_RANK)
        bCs = _get_or_create_child(rPr, "w:bCs", rank_map=_RPR_RANK)
        if bold:
            if qn("w:val") in b.attrib:
                del b.attrib[qn("w:val")]
            if qn("w:val") in bCs.attrib:
                del bCs.attrib[qn("w:val")]
        else:
            b.set(qn("w:val"), "0")
            bCs.set(qn("w:val"), "0")

    if italic is not None:
        it = _get_or_create_child(rPr, "w:i", rank_map=_RPR_RANK)
        itCs = _get_or_create_child(rPr, "w:iCs", rank_map=_RPR_RANK)
        if italic:
            if qn("w:val") in it.attrib:
                del it.attrib[qn("w:val")]
            if qn("w:val") in itCs.attrib:
                del itCs.attrib[qn("w:val")]
        else:
            it.set(qn("w:val"), "0")
            itCs.set(qn("w:val"), "0")

    color_el = _get_or_create_child(rPr, "w:color", rank_map=_RPR_RANK)
    for tc_attr in ("w:themeColor", "w:themeTint", "w:themeShade"):
        attr_q = qn(tc_attr)
        if attr_q in color_el.attrib:
            del color_el.attrib[attr_q]
    color_el.set(qn("w:val"), color_hex)


def _apply_ppr_layout(
    pPr,
    align: str,
    space_before: Optional[float],
    space_after: Optional[float],
    line_rule: str,
    line_value: float,
    first_line_chars: Optional[float] = None,
    ref_size_pt: float = 12.0,
    clear_indent: bool = False,
    has_num: bool = False,
    has_visual_obj: bool = False,
) -> None:
    """设置段落对齐、段前/段后间距、行距与首行缩进（保护 sectPr、列表悬挂缩进及含行内图/公式段落不被固定行距裁切）。"""
    if align and align != "keep":
        jc = _get_or_create_child(pPr, "w:jc", rank_map=_PPR_RANK)
        jc.set(qn("w:val"), align)

    eff_line_rule = "atleast" if (line_rule == "exact" and has_visual_obj) else line_rule
    if space_before is not None or space_after is not None or eff_line_rule != "keep":
        sp = _get_or_create_child(pPr, "w:spacing", rank_map=_PPR_RANK)
        if space_before is not None:
            for attr in ("w:beforeAutospacing", "w:beforeLines"):
                aq = qn(attr)
                if aq in sp.attrib:
                    del sp.attrib[aq]
            sp.set(qn("w:before"), str(int(round(space_before * 20.0))))
        if space_after is not None:
            for attr in ("w:afterAutospacing", "w:afterLines"):
                aq = qn(attr)
                if aq in sp.attrib:
                    del sp.attrib[aq]
            sp.set(qn("w:after"), str(int(round(space_after * 20.0))))
        if eff_line_rule == "exact" and line_value > 0:
            sp.set(qn("w:line"), str(int(round(line_value * 20.0))))
            sp.set(qn("w:lineRule"), "exact")
        elif eff_line_rule == "atleast" and line_value > 0:
            sp.set(qn("w:line"), str(int(round(line_value * 20.0))))
            sp.set(qn("w:lineRule"), "atLeast")
        elif eff_line_rule == "multiple" and line_value > 0:
            sp.set(qn("w:line"), str(int(round(line_value * 240.0))))
            sp.set(qn("w:lineRule"), "auto")

    if clear_indent and not has_num:
        ind = _get_or_create_child(pPr, "w:ind", rank_map=_PPR_RANK)
        for attr in ("w:hanging", "w:hangingChars"):
            aq = qn(attr)
            if aq in ind.attrib:
                del ind.attrib[aq]
        ind.set(qn("w:firstLineChars"), "0")
        ind.set(qn("w:firstLine"), "0")
    elif first_line_chars is not None and not has_num:
        ind = _get_or_create_child(pPr, "w:ind", rank_map=_PPR_RANK)
        for attr in ("w:hanging", "w:hangingChars"):
            aq = qn(attr)
            if aq in ind.attrib:
                del ind.attrib[aq]
        if first_line_chars > 0:
            ind.set(qn("w:firstLineChars"), str(int(round(first_line_chars * 100.0))))
            ind.set(qn("w:firstLine"), str(int(round(first_line_chars * ref_size_pt * 20.0))))
        else:
            ind.set(qn("w:firstLineChars"), "0")
            ind.set(qn("w:firstLine"), "0")


def _format_paragraph_runs(
    p_el,
    cn_font: str,
    en_font: str,
    size_pt: float,
    bold: Optional[bool],
    italic: Optional[bool],
    color_hex: str,
) -> int:
    """修改段落内所有可见文本 run（含 w:hyperlink / w:ins / w:sdt / w:smartTag / w:fldSimple），严禁破坏图片、域指令与书签。"""
    touched = 0
    t_tag = qn("w:t")
    instr_tag = qn("w:instrText")
    for r_el in _iter_inline_runs(p_el):
        if r_el.find(instr_tag) is not None:
            continue
        if r_el.find(t_tag) is None:
            continue
        rPr = _get_or_create_child(r_el, "w:rPr", insert_first=True)
        _apply_rpr_style(rPr, cn_font, en_font, size_pt, bold, italic, color_hex)
        touched += 1
    return touched


def _get_numbering_root(doc):
    """安全获取 word/numbering.xml 根节点；无编号部件时直接返回 None（不触发 python-docx NotImplementedError）。"""
    if RT is None:
        return None
    try:
        part = doc.part.part_related_by(RT.NUMBERING)
        return part.element if part is not None else None
    except KeyError:
        return None
    except Exception:
        return None


def _build_numbering_lookups(n_root) -> Tuple[Dict[str, str], Dict[Tuple[str, str], str]]:
    """
    构建：
    1) numId -> abstractNumId
    2) (abstractNumId, styleId) -> ilvl（支持 Word 样式绑定多级列表省略 w:ilvl 的标准写法）
    """
    num_to_abstract: Dict[str, str] = {}
    style_to_ilvl: Dict[Tuple[str, str], str] = {}
    if n_root is None:
        return num_to_abstract, style_to_ilvl

    for num_el in n_root.findall(qn("w:num")):
        nid = num_el.get(qn("w:numId"))
        abs_el = num_el.find(qn("w:abstractNumId"))
        if nid and abs_el is not None and abs_el.get(qn("w:val")):
            num_to_abstract[str(nid)] = str(abs_el.get(qn("w:val")))

    for abs_el in n_root.findall(qn("w:abstractNum")):
        aid = str(abs_el.get(qn("w:abstractNumId")) or "")
        if not aid:
            continue
        for lvl_el in abs_el.findall(qn("w:lvl")):
            ilvl = str(lvl_el.get(qn("w:ilvl")) or "0")
            ps = lvl_el.find(qn("w:pStyle"))
            if ps is not None and ps.get(qn("w:val")):
                style_to_ilvl[(aid, str(ps.get(qn("w:val"))))] = ilvl

    return num_to_abstract, style_to_ilvl


def _extract_para_num_key(
    para,
    num_to_abstract: Dict[str, str],
    style_to_ilvl: Dict[Tuple[str, str], str],
) -> Optional[Tuple[str, str]]:
    """
    沿段落 pPr -> 完整样式继承链解析有效 (numId, ilvl)：
    - 若段落显式设 numId="0"，表示关闭编号，返回 None；
    - 支持段落仅覆盖 ilvl 而从样式继承 numId；
    - 支持样式绑定多级标题列表省略 ilvl 时通过 <w:lvl><w:pStyle> 反查真实 ilvl。
    """
    eff_num_id: Optional[str] = None
    eff_ilvl: Optional[str] = None
    style_ids: List[str] = []

    pPr = para._element.find(qn("w:pPr"))
    numPr = pPr.find(qn("w:numPr")) if pPr is not None else None
    if numPr is not None:
        nid_el = numPr.find(qn("w:numId"))
        if nid_el is not None and nid_el.get(qn("w:val")) is not None:
            eff_num_id = str(nid_el.get(qn("w:val")))
            if eff_num_id == "0":
                return None
        ilvl_el = numPr.find(qn("w:ilvl"))
        if ilvl_el is not None and ilvl_el.get(qn("w:val")) is not None:
            eff_ilvl = str(ilvl_el.get(qn("w:val")))

    seen_style_els = set()
    cur_style = para.style
    while cur_style is not None:
        st_el = getattr(cur_style, "_element", None)
        if st_el is None or st_el in seen_style_els:
            break
        seen_style_els.add(st_el)
        sid = st_el.get(qn("w:styleId"))
        if sid:
            style_ids.append(str(sid))

        st_pPr = st_el.find(qn("w:pPr"))
        st_numPr = st_pPr.find(qn("w:numPr")) if st_pPr is not None else None
        if st_numPr is not None:
            if eff_num_id is None:
                nid_el = st_numPr.find(qn("w:numId"))
                if nid_el is not None and nid_el.get(qn("w:val")) is not None:
                    eff_num_id = str(nid_el.get(qn("w:val")))
                    if eff_num_id == "0":
                        return None
            if eff_ilvl is None:
                ilvl_el = st_numPr.find(qn("w:ilvl"))
                if ilvl_el is not None and ilvl_el.get(qn("w:val")) is not None:
                    eff_ilvl = str(ilvl_el.get(qn("w:val")))
        cur_style = getattr(cur_style, "base_style", None)

    if not eff_num_id or eff_num_id == "0":
        return None

    if eff_ilvl is None:
        aid = num_to_abstract.get(eff_num_id)
        if aid:
            for sid in style_ids:
                mapped = style_to_ilvl.get((aid, sid))
                if mapped is not None:
                    eff_ilvl = mapped
                    break
    if eff_ilvl is None:
        eff_ilvl = "0"

    return eff_num_id, eff_ilvl


def _sync_heading_styles_and_numbering(
    doc,
    cfg: Dict[str, Any],
    n_root,
    num_to_abstract: Dict[str, str],
    heading_num_usage: Dict[Tuple[str, str], Set[int]],
    non_heading_num_usage: Set[Tuple[str, str]],
) -> None:
    """同步内置 Heading 1~6 段落样式定义，以及仅被单一标题级别独占的 numbering.xml (含 lvlOverride) 编号级字体。"""
    headings_cfg = cfg["headings"]
    line_rule = cfg["line_rule"]
    line_value = cfg["line_value"]

    # 1) 同步文档内对应的标题段落样式定义
    for st in doc.styles:
        st_el = getattr(st, "_element", None)
        if st_el is None:
            continue
        if (st_el.get(qn("w:type")) or "paragraph") != "paragraph":
            continue
        st_name = (getattr(st, "name", "") or "").replace(" ", "")
        m = re.fullmatch(r"(?:Heading|标题)([1-6])", st_name, re.IGNORECASE)
        if not m:
            continue
        lvl = int(m.group(1))
        hcfg = headings_cfg.get(lvl)
        if not hcfg or not hcfg["enabled"]:
            continue
        st_has_num = False
        st_pPr_existing = st_el.find(qn("w:pPr"))
        if st_pPr_existing is not None:
            np = st_pPr_existing.find(qn("w:numPr"))
            if np is not None:
                nid = np.find(qn("w:numId"))
                if nid is not None and (nid.get(qn("w:val")) or "0") != "0":
                    st_has_num = True

        st_pPr = _get_or_create_child(st_el, "w:pPr", rank_map=_STYLE_RANK)
        _apply_ppr_layout(
            st_pPr,
            hcfg["align"],
            hcfg["space_before"],
            hcfg["space_after"],
            line_rule,
            line_value,
            clear_indent=cfg["clear_heading_indent"],
            has_num=st_has_num,
        )
        st_rPr = _get_or_create_child(st_el, "w:rPr", rank_map=_STYLE_RANK)
        _apply_rpr_style(
            st_rPr,
            hcfg["cn_font"],
            hcfg["en_font"],
            hcfg["size_pt"],
            hcfg["bold"],
            hcfg["italic"],
            hcfg["color"],
        )

    # 2) 安全同步 numbering.xml（仅修改被单一标题级别独占且不与任何正文/表格列表共用的 abstractNum/ilvl 及 lvlOverride）
    if not cfg["sync_numbering"] or n_root is None or not heading_num_usage:
        return
    try:
        abs_non_heading: Set[Tuple[str, str]] = set()
        for nid, ilvl in non_heading_num_usage:
            aid = num_to_abstract.get(nid)
            if aid:
                abs_non_heading.add((aid, ilvl))

        abs_heading_lvls: Dict[Tuple[str, str], Set[int]] = {}
        for (nid, ilvl), lvls in heading_num_usage.items():
            aid = num_to_abstract.get(nid)
            if not aid:
                continue
            abs_heading_lvls.setdefault((aid, ilvl), set()).update(lvls)

        # 2a) 更新 abstractNum/lvl
        for abs_el in n_root.findall(qn("w:abstractNum")):
            aid = str(abs_el.get(qn("w:abstractNumId")) or "")
            if not aid:
                continue
            for lvl_el in abs_el.findall(qn("w:lvl")):
                ilvl = str(lvl_el.get(qn("w:ilvl")) or "0")
                key = (aid, ilvl)
                if key in abs_non_heading:
                    continue
                lvls = abs_heading_lvls.get(key)
                if not lvls or len(lvls) != 1:
                    continue
                h_lvl = next(iter(lvls))
                hcfg = headings_cfg.get(h_lvl)
                if not hcfg or not hcfg["enabled"]:
                    continue
                lvl_rPr = _get_or_create_child(lvl_el, "w:rPr")
                _apply_rpr_style(
                    lvl_rPr,
                    hcfg["cn_font"],
                    hcfg["en_font"],
                    hcfg["size_pt"],
                    hcfg["bold"],
                    hcfg["italic"],
                    hcfg["color"],
                )

        # 2b) 同步具体 <w:num><w:lvlOverride><w:lvl>（避免覆盖规则残留旧字体）
        for num_el in n_root.findall(qn("w:num")):
            nid = str(num_el.get(qn("w:numId")) or "")
            if not nid:
                continue
            for ov_el in num_el.findall(qn("w:lvlOverride")):
                ilvl = str(ov_el.get(qn("w:ilvl")) or "0")
                lvl_el = ov_el.find(qn("w:lvl"))
                if lvl_el is None:
                    continue
                if (nid, ilvl) in non_heading_num_usage:
                    continue
                lvls = heading_num_usage.get((nid, ilvl))
                if not lvls or len(lvls) != 1:
                    continue
                h_lvl = next(iter(lvls))
                hcfg = headings_cfg.get(h_lvl)
                if not hcfg or not hcfg["enabled"]:
                    continue
                lvl_rPr = _get_or_create_child(lvl_el, "w:rPr")
                _apply_rpr_style(
                    lvl_rPr,
                    hcfg["cn_font"],
                    hcfg["en_font"],
                    hcfg["size_pt"],
                    hcfg["bold"],
                    hcfg["italic"],
                    hcfg["color"],
                )
    except Exception:
        pass


def _upgrade_legacy_doc_to_docx(doc_path: Path, dst_docx: Path) -> None:
    """使用 Word / WPS COM（强制禁用宏 + 虚拟密码防弹窗死锁 + 只读打开）将旧版 .doc 升级到临时 .docx。"""
    import pythoncom
    import pywintypes
    import win32com.client

    if bridge.is_cancelled():
        raise InterruptedError("任务已由用户中止")

    word = None
    doc = None
    pythoncom.CoInitialize()
    try:
        try:
            word, prog_id = com_office.dispatch_word_app(win32com.client.DispatchEx)
        except Exception as exc:
            raise RuntimeError("未能启动本机 Microsoft Word / WPS，无法升级旧版 .doc 文档（请安装 Office/WPS 或先将文件另存为 .docx）") from exc
        if prog_id == "Word.Application":
            word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        else:
            try:
                word.AutomationSecurity = 3
            except Exception:
                pass
        for attr, val in (("Visible", False), ("DisplayAlerts", 0)):
            try:
                setattr(word, attr, val)
            except Exception:
                pass
        try:
            doc = com_office.open_word_document(word, str(doc_path.resolve()), read_only=True, prog_id=prog_id)
            if bridge.is_cancelled():
                raise InterruptedError("任务已由用户中止")
            doc.SaveAs(str(dst_docx.resolve()), FileFormat=16)  # wdFormatXMLDocument
            doc.Close(0)
            doc = None
        except pywintypes.com_error as exc:
            raise RuntimeError("旧版 .doc 打开或转换失败（可能受密码保护、文件损坏或 Word/WPS 处于弹窗状态）") from exc
    finally:
        if doc is not None:
            try:
                doc.Close(0)
            except Exception:
                pass
            doc = None
        if word is not None:
            try:
                word.Quit(0)  # wdDoNotSaveChanges
            except Exception:
                pass
            word = None
        gc.collect()
        pythoncom.CoUninitialize()


def _refresh_docx_fields_com(docx_path: Path) -> Tuple[bool, str]:
    """
    通过 Word / WPS COM 在独立临时副本上刷新目录、图表目录及全部域并重分页，
    校验 ZIP 完整后再原子替换目标文件，失败绝不破坏原排版结果。
    返回 (成功与否, 失败原因)。
    """
    import pythoncom
    import win32com.client

    if bridge.is_cancelled():
        raise InterruptedError("任务已由用户中止")

    work_copy = docx_path.with_name(f"{docx_path.stem}.comtmp.docx")
    word = None
    doc = None
    pythoncom.CoInitialize()
    try:
        shutil.copy2(docx_path, work_copy)
        try:
            word, prog_id = com_office.dispatch_word_app(win32com.client.DispatchEx)
        except Exception:
            return False, "unavailable"

        if prog_id == "Word.Application":
            word.AutomationSecurity = 3
        else:
            try:
                word.AutomationSecurity = 3
            except Exception:
                pass
        for attr, val in (("Visible", False), ("DisplayAlerts", 0)):
            try:
                setattr(word, attr, val)
            except Exception:
                pass

        doc = com_office.open_word_document(word, str(work_copy.resolve()), read_only=False, prog_id=prog_id)
        if bridge.is_cancelled():
            raise InterruptedError("任务已由用户中止")

        try:
            doc.Repaginate()
        except Exception:
            pass
        try:
            for story in doc.StoryRanges:
                cur = story
                guard = 0
                while cur is not None and guard < 200:
                    guard += 1
                    try:
                        cur.Fields.Update()
                    except Exception:
                        pass
                    try:
                        cur = cur.NextStoryRange
                    except Exception:
                        break
        except Exception:
            try:
                doc.Fields.Update()
            except Exception:
                pass
        try:
            for toc in doc.TablesOfContents:
                toc.Update()
        except Exception:
            pass
        try:
            for tof in doc.TablesOfFigures:
                tof.Update()
        except Exception:
            pass
        try:
            doc.Repaginate()
        except Exception:
            pass
        try:
            for toc in doc.TablesOfContents:
                toc.UpdatePageNumbers()
        except Exception:
            pass

        doc.Save()
        doc.Close(0)
        doc = None
        word.Quit(0)
        word = None
        gc.collect()

        if work_copy.is_file() and work_copy.stat().st_size > 1024 and zipfile.is_zipfile(str(work_copy)):
            os.replace(str(work_copy), str(docx_path))
            return True, ""
        return False, "error"
    except InterruptedError:
        raise
    except Exception as exc:
        return False, str(exc)
    finally:
        if doc is not None:
            try:
                doc.Close(0)
            except Exception:
                pass
            doc = None
        if word is not None:
            try:
                word.Quit(0)
            except Exception:
                pass
            word = None
        gc.collect()
        pythoncom.CoUninitialize()
        try:
            if work_copy.exists():
                work_copy.unlink()
        except OSError:
            pass


def _extract_sectpr_usable_twips(sect_pr, gutter_at_top: bool = False) -> int:
    """从 <w:sectPr> 计算版心可用宽度（twips），扣除左右页边距及装订线宽度（gutter）。"""
    pg_w = 11906
    mar_l = 1440
    mar_r = 1440
    gutter = 0
    if sect_pr is not None:
        pgSz = sect_pr.find(qn("w:pgSz"))
        if pgSz is not None:
            try:
                val = int(pgSz.get(qn("w:w")) or 0)
                if val > 2000:
                    pg_w = val
            except ValueError:
                pass
        pgMar = sect_pr.find(qn("w:pgMar"))
        if pgMar is not None:
            try:
                ml = int(pgMar.get(qn("w:left")) or 1440)
                mr = int(pgMar.get(qn("w:right")) or 1440)
                if ml >= 0 and mr >= 0:
                    mar_l, mar_r = ml, mr
                if not gutter_at_top:
                    gt = int(pgMar.get(qn("w:gutter")) or 0)
                    if gt > 0:
                        gutter = gt
            except ValueError:
                pass
    return max(2880, pg_w - mar_l - mar_r - gutter)


def _build_body_section_width_map(doc) -> Dict[Any, int]:
    """将正文每个顶级段落/表格元素映射到其所在节的版心可用宽度（twips），兼容横竖混排与装订线。"""
    body_el = doc.element.body
    width_map: Dict[Any, int] = {}
    if body_el is None:
        return width_map

    gutter_at_top = False
    try:
        gutter_at_top = doc.settings.element.find(qn("w:gutterAtTop")) is not None
    except Exception:
        pass

    p_tag = qn("w:p")
    ppr_tag = qn("w:pPr")
    sect_tag = qn("w:sectPr")
    pending: List[Any] = []
    for child in list(body_el):
        if child.tag == sect_tag:
            w_twips = _extract_sectpr_usable_twips(child, gutter_at_top=gutter_at_top)
            for item in pending:
                width_map[item] = w_twips
            pending.clear()
            continue
        pending.append(child)
        if child.tag == p_tag:
            ppr = child.find(ppr_tag)
            sec_el = ppr.find(sect_tag) if ppr is not None else None
            if sec_el is not None:
                w_twips = _extract_sectpr_usable_twips(sec_el, gutter_at_top=gutter_at_top)
                for item in pending:
                    width_map[item] = w_twips
                pending.clear()

    if pending:
        fallback = _extract_sectpr_usable_twips(body_el.find(sect_tag), gutter_at_top=gutter_at_top)
        for item in pending:
            width_map[item] = fallback
    return width_map


def _apply_table_layout_rules(tbl, tables_cfg: Dict[str, Any], usable_twips: int) -> None:
    """对表格应用标书级排版规则（严格遵循 ECMA-376，仅操作当前表的直接行列，绝不污染嵌套表或合并单元格）。"""
    tbl_el = tbl._tbl
    direct_trs = tbl_el.findall(qn("w:tr"))
    if tables_cfg.get("autofit_width"):
        tblPr = _get_or_create_child(tbl_el, "w:tblPr", insert_first=True)
        tblW = _get_or_create_child(tblPr, "w:tblW", rank_map=_TBLPR_RANK)
        tblW.set(qn("w:w"), "5000")
        tblW.set(qn("w:type"), "pct")
        tblLayout = _get_or_create_child(tblPr, "w:tblLayout", rank_map=_TBLPR_RANK)
        tblLayout.set(qn("w:type"), "autofit")

        # 若表格带有正向左缩进 w:tblInd，将其归零防止 100% 宽度仍溢出右边距
        tblInd = tblPr.find(qn("w:tblInd"))
        if tblInd is not None:
            try:
                if int(tblInd.get(qn("w:w")) or 0) > 0:
                    tblInd.set(qn("w:w"), "0")
                    tblInd.set(qn("w:type"), "dxa")
            except ValueError:
                pass

        tblGrid = tbl_el.find(qn("w:tblGrid"))
        cols = tblGrid.findall(qn("w:gridCol")) if tblGrid is not None else []
        col_widths: List[int] = []
        for gc in cols:
            try:
                col_widths.append(int(gc.get(qn("w:w")) or 0))
            except ValueError:
                col_widths.append(0)
        total_grid = sum(col_widths)

        if total_grid > usable_twips and total_grid > 0:
            ratio = usable_twips / float(total_grid)
            new_col_widths = [max(240, int(round(w * ratio))) if w > 0 else 0 for w in col_widths]
            for gc, nw in zip(cols, new_col_widths):
                if nw > 0:
                    gc.set(qn("w:w"), str(nw))

            # 仅遍历当前表的直接 <w:tr>/<w:tc>，并按 gridBefore + gridSpan 精确对齐合并单元格 dxa 宽度
            for tr in direct_trs:
                grid_offset = 0
                trPr = tr.find(qn("w:trPr"))
                if trPr is not None:
                    gb = trPr.find(qn("w:gridBefore"))
                    if gb is not None:
                        try:
                            grid_offset = max(0, int(gb.get(qn("w:val")) or 0))
                        except ValueError:
                            grid_offset = 0
                for tc in tr.findall(qn("w:tc")):
                    tcPr = tc.find(qn("w:tcPr"))
                    span = 1
                    if tcPr is not None:
                        gs = tcPr.find(qn("w:gridSpan"))
                        if gs is not None:
                            try:
                                span = max(1, int(gs.get(qn("w:val")) or 1))
                            except ValueError:
                                span = 1
                        tcW = tcPr.find(qn("w:tcW"))
                        if tcW is not None and (tcW.get(qn("w:type")) or "dxa").lower() == "dxa":
                            spanned = new_col_widths[grid_offset : grid_offset + span]
                            if spanned and all(w > 0 for w in spanned):
                                tcW.set(qn("w:w"), str(sum(spanned)))
                            else:
                                try:
                                    ow = int(tcW.get(qn("w:w")) or 0)
                                    if ow > 0:
                                        tcW.set(qn("w:w"), str(max(240, int(round(ow * ratio)))))
                                except ValueError:
                                    pass
                    grid_offset += span
        elif total_grid == 0:
            # tblGrid 缺失或全 0 时，检查各直接行 dxa 宽总和是否超宽
            max_row_w = 0
            for tr in direct_trs:
                rw = 0
                for tc in tr.findall(qn("w:tc")):
                    tcPr = tc.find(qn("w:tcPr"))
                    tcW = tcPr.find(qn("w:tcW")) if tcPr is not None else None
                    if tcW is not None and (tcW.get(qn("w:type")) or "dxa").lower() == "dxa":
                        try:
                            rw += max(0, int(tcW.get(qn("w:w")) or 0))
                        except ValueError:
                            pass
                if rw > max_row_w:
                    max_row_w = rw
            if max_row_w > usable_twips:
                ratio = usable_twips / float(max_row_w)
                for tr in direct_trs:
                    for tc in tr.findall(qn("w:tc")):
                        tcPr = tc.find(qn("w:tcPr"))
                        tcW = tcPr.find(qn("w:tcW")) if tcPr is not None else None
                        if tcW is not None and (tcW.get(qn("w:type")) or "dxa").lower() == "dxa":
                            try:
                                ow = int(tcW.get(qn("w:w")) or 0)
                                if ow > 0:
                                    tcW.set(qn("w:w"), str(max(240, int(round(ow * ratio)))))
                            except ValueError:
                                pass

    if tables_cfg.get("repeat_header") and len(direct_trs) >= 2:
        trPr = direct_trs[0].get_or_add_trPr()
        th = _get_or_create_child(trPr, "w:tblHeader", rank_map=_TRPR_RANK)
        if qn("w:val") in th.attrib:
            del th.attrib[qn("w:val")]

    if tables_cfg.get("prevent_row_split"):
        for tr in direct_trs:
            trPr = tr.get_or_add_trPr()
            cs = _get_or_create_child(trPr, "w:cantSplit", rank_map=_TRPR_RANK)
            if qn("w:val") in cs.attrib:
                del cs.attrib[qn("w:val")]


_PIC_GRAPHIC_URI = "http://schemas.openxmlformats.org/drawingml/2006/picture"


def _iter_inline_picture_drawings(p_el):
    """仅返回段落内直接内联单图 <w:drawing>/<wp:inline> 及其直属 <pic:pic>，严格避开浮动封面锚点、组合图、文本框、图表与删除修订。"""
    inline_tag = f"{{{_WP_NS}}}inline"
    graphic_tag = f"{{{_A_NS}}}graphic"
    gdata_tag = f"{{{_A_NS}}}graphicData"
    pic_tag = f"{{{_PIC_NS}}}pic"
    drawing_tag = qn("w:drawing")

    for r_el in _iter_inline_runs(p_el):
        for drw in r_el.findall(drawing_tag):
            inline_el = drw.find(inline_tag)
            if inline_el is None:
                # 跳过 <wp:anchor> 浮动/封面背景图形，防止破坏封面满页底图
                continue
            graphic = inline_el.find(graphic_tag)
            gdata = graphic.find(gdata_tag) if graphic is not None else None
            if gdata is None or gdata.get("uri") != _PIC_GRAPHIC_URI:
                continue
            pic_el = gdata.find(pic_tag)
            if pic_el is None:
                continue
            yield inline_el, pic_el


def _format_document_images(doc, img_cfg: Dict[str, Any], width_map: Dict[Any, int]) -> int:
    """按所在节版心宽度等比缩放正文内联插图并居中（严禁破坏组合图形、文本框、图表及浮动封面背景）。"""
    if not img_cfg.get("enabled"):
        return 0
    max_w_pct = float(img_cfg.get("max_width_pct", 88.0))
    scale_mode = img_cfg.get("scale_mode", "shrink_only")
    center_align = bool(img_cfg.get("center_align", True))
    extent_tag = f"{{{_WP_NS}}}extent"
    a_ext_tag = f"{{{_A_NS}}}ext"
    pic_sppr_tag = f"{{{_PIC_NS}}}spPr"
    a_xfrm_tag = f"{{{_A_NS}}}xfrm"

    resized_count = 0
    for para in doc.paragraphs:
        if bridge.is_cancelled():
            raise InterruptedError("任务已由用户中止")
        p_el = para._element
        pic_pairs = list(_iter_inline_picture_drawings(p_el))
        if not pic_pairs:
            continue

        usable_twips = width_map.get(p_el, 9026)
        usable_emu = usable_twips * 635
        target_cx = max(914400, int(round(usable_emu * (max_w_pct / 100.0))))
        has_substantial_img = False

        for inline_el, pic_el in pic_pairs:
            ext_el = inline_el.find(extent_tag)
            if ext_el is None:
                continue
            try:
                old_cx = int(ext_el.get("cx") or 0)
                old_cy = int(ext_el.get("cy") or 0)
            except ValueError:
                continue
            if old_cx <= 0 or old_cy <= 0:
                continue
            if old_cx >= 457200:  # >= 0.5 inch
                has_substantial_img = True

            need_scale = False
            if scale_mode == "shrink_only":
                need_scale = old_cx > target_cx
            elif scale_mode == "fit_width":
                need_scale = old_cx >= 1097280 and abs(old_cx - target_cx) > 18000

            if not need_scale:
                continue
            ratio = target_cx / float(old_cx)
            new_cx = max(1, int(round(old_cx * ratio)))
            new_cy = max(1, int(round(old_cy * ratio)))
            ext_el.set("cx", str(new_cx))
            ext_el.set("cy", str(new_cy))

            # 仅更新当前直属 <pic:pic>/<pic:spPr>/<a:xfrm>/<a:ext>
            spPr = pic_el.find(pic_sppr_tag)
            xfrm = spPr.find(a_xfrm_tag) if spPr is not None else None
            a_ext = xfrm.find(a_ext_tag) if xfrm is not None else None
            if a_ext is not None:
                a_ext.set("cx", str(new_cx))
                a_ext.set("cy", str(new_cy))
            resized_count += 1

        if center_align and has_substantial_img:
            visible_txt = _extract_visible_para_text(p_el).strip()
            if not visible_txt:
                pPr = _get_or_create_child(p_el, "w:pPr", insert_first=True)
                jc = _get_or_create_child(pPr, "w:jc", rank_map=_PPR_RANK)
                jc.set(qn("w:val"), "center")
                ind = _get_or_create_child(pPr, "w:ind", rank_map=_PPR_RANK)
                for attr in ("w:hanging", "w:hangingChars"):
                    aq = qn(attr)
                    if aq in ind.attrib:
                        del ind.attrib[aq]
                ind.set(qn("w:firstLineChars"), "0")
                ind.set(qn("w:firstLine"), "0")
                sp = pPr.find(qn("w:spacing"))
                if sp is not None and sp.get(qn("w:lineRule")) == "exact":
                    sp.set(qn("w:lineRule"), "atLeast")

    return resized_count


def _append_ooxml_field(para, field_instr: str, cn_font: str = "宋体", en_font: str = "Times New Roman", size_pt: float = 9.0, color_hex: str = "000000") -> None:
    """向段落插入标准 Word 复域（带 w:dirty="true" 提示打开时自动刷新页码）。"""
    p_el = para._element
    for ftype in ("begin", "instr", "separate", "placeholder", "end"):
        r_el = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        _apply_rpr_style(rPr, cn_font, en_font, size_pt, False, False, color_hex)
        r_el.append(rPr)
        if ftype in ("begin", "separate", "end"):
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), ftype)
            if ftype == "begin":
                fc.set(qn("w:dirty"), "true")
            r_el.append(fc)
        elif ftype == "instr":
            it = OxmlElement("w:instrText")
            it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            it.text = f" {field_instr} "
            r_el.append(it)
        else:
            t_el = OxmlElement("w:t")
            t_el.text = "1"
            r_el.append(t_el)
        p_el.append(r_el)


def _append_styled_text_run(para, text: str, cn_font: str = "宋体", en_font: str = "Times New Roman", size_pt: float = 9.0, color_hex: str = "000000") -> None:
    r_el = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    _apply_rpr_style(rPr, cn_font, en_font, size_pt, False, False, color_hex)
    r_el.append(rPr)
    t_el = OxmlElement("w:t")
    t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_el.text = text
    r_el.append(t_el)
    para._element.append(r_el)


def _clear_header_footer_element(hf):
    """彻底清空页眉/页脚容器内的全部子节点（包括旧表格 <w:tbl>、页码控件 <w:sdt> 及旧样式段落），返回唯一干净段落。"""
    hf_el = hf._element
    for ch in list(hf_el):
        hf_el.remove(ch)
    hf_el.append(OxmlElement("w:p"))
    return hf.paragraphs[0]


def _write_header_content(hdr, hdr_text: str, hdr_align: str) -> None:
    hp = _clear_header_footer_element(hdr)
    pPr = _get_or_create_child(hp._element, "w:pPr", insert_first=True)
    jc = _get_or_create_child(pPr, "w:jc", rank_map=_PPR_RANK)
    jc.set(qn("w:val"), hdr_align)
    pBdr = _get_or_create_child(pPr, "w:pBdr", rank_map=_PPR_RANK)
    bottom = _get_or_create_child(pBdr, "w:bottom", rank_map=_PBDR_RANK)
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), "64748B")
    _append_styled_text_run(hp, hdr_text, cn_font="宋体", en_font="Times New Roman", size_pt=9.0, color_hex="334155")


def _write_footer_page_number(ftr, pn_fmt: str) -> None:
    fp = _clear_header_footer_element(ftr)
    pPr = _get_or_create_child(fp._element, "w:pPr", insert_first=True)
    jc = _get_or_create_child(pPr, "w:jc", rank_map=_PPR_RANK)
    jc.set(qn("w:val"), "center")

    if pn_fmt == "x_of_y":
        _append_styled_text_run(fp, "第 ", size_pt=9.0)
        _append_ooxml_field(fp, "PAGE", size_pt=9.0)
        _append_styled_text_run(fp, " 页 共 ", size_pt=9.0)
        _append_ooxml_field(fp, "NUMPAGES", size_pt=9.0)
        _append_styled_text_run(fp, " 页", size_pt=9.0)
    elif pn_fmt == "slash":
        _append_ooxml_field(fp, "PAGE", size_pt=9.0)
        _append_styled_text_run(fp, " / ", size_pt=9.0)
        _append_ooxml_field(fp, "NUMPAGES", size_pt=9.0)
    elif pn_fmt == "dash":
        _append_styled_text_run(fp, "- ", size_pt=9.0)
        _append_ooxml_field(fp, "PAGE", size_pt=9.0)
        _append_styled_text_run(fp, " -", size_pt=9.0)
    else:
        _append_ooxml_field(fp, "PAGE", size_pt=9.0)


def _apply_header_footer(doc, hf_cfg: Dict[str, Any]) -> bool:
    """统一写入规范页眉（含下横线）与 Word 原生动态页码页脚，兼容奇偶页、首页封面跳过并彻底清理旧表格/SDT页码。"""
    if not hf_cfg.get("enabled"):
        return False
    hdr_text = (hf_cfg.get("header_text") or "").strip()
    pn_fmt = hf_cfg.get("page_number_format", "none")
    if not hdr_text and pn_fmt == "none":
        return False

    skip_first = bool(hf_cfg.get("skip_first_page", True))
    hdr_align = hf_cfg.get("header_align", "center")
    use_even = bool(getattr(doc.settings, "odd_and_even_pages_header_footer", False))

    for s_idx, sec in enumerate(doc.sections):
        if s_idx == 0:
            sec.different_first_page_header_footer = skip_first
            if skip_first:
                if hdr_text and sec.first_page_header is not None:
                    _clear_header_footer_element(sec.first_page_header)
                if pn_fmt != "none" and sec.first_page_footer is not None:
                    _clear_header_footer_element(sec.first_page_footer)

        if hdr_text and (s_idx == 0 or not sec.header.is_linked_to_previous):
            _write_header_content(sec.header, hdr_text, hdr_align)
            if use_even and (s_idx == 0 or not sec.even_page_header.is_linked_to_previous):
                _write_header_content(sec.even_page_header, hdr_text, hdr_align)

        if pn_fmt != "none" and (s_idx == 0 or not sec.footer.is_linked_to_previous):
            _write_footer_page_number(sec.footer, pn_fmt)
            if use_even and (s_idx == 0 or not sec.even_page_footer.is_linked_to_previous):
                _write_footer_page_number(sec.even_page_footer, pn_fmt)

    # 写入 <w:updateFields w:val="true"/> 提示 Word/WPS 打开时自动刷新 PAGE/NUMPAGES 缓存值
    if pn_fmt != "none":
        try:
            settings_el = doc.settings.element
            uf = settings_el.find(qn("w:updateFields"))
            if uf is None:
                uf = OxmlElement("w:updateFields")
                settings_el.append(uf)
            uf.set(qn("w:val"), "true")
        except Exception:
            pass

    return True


def _format_single_docx(src_docx: Path, dst_docx: Path, cfg: Dict[str, Any]) -> Dict[str, Any]:
    doc = _open_docx_document(src_docx)
    headings_cfg = cfg["headings"]
    body_cfg = cfg["body"]
    tables_cfg = cfg["tables"]
    detect_fake = cfg["detect_fake_headings"]
    promote_fake = cfg["promote_fake_outline"]

    n_root = _get_numbering_root(doc)
    num_to_abstract, style_to_ilvl = _build_numbering_lookups(n_root)
    all_body_paras = list(doc.paragraphs)
    toc_els = _compute_toc_paragraph_set(all_body_paras)

    heading_counts: Dict[int, int] = {i: 0 for i in range(1, 7)}
    fake_promoted = 0
    body_count = 0
    table_para_count = 0
    heading_num_usage: Dict[Tuple[str, str], Set[int]] = {}
    non_heading_num_usage: Set[Tuple[str, str]] = set()

    for para in all_body_paras:
        if bridge.is_cancelled():
            raise InterruptedError("任务已由用户中止")
        num_key = _extract_para_num_key(para, num_to_abstract, style_to_ilvl)
        raw_txt = _extract_visible_para_text(para._element).strip()
        if not raw_txt:
            if num_key is not None:
                non_heading_num_usage.add(num_key)
            continue

        lvl = _get_true_outline_level(para, toc_els=toc_els)
        is_fake = False
        if lvl is None and detect_fake:
            lvl = _detect_fake_heading_level(para, toc_els=toc_els)
            is_fake = lvl is not None

        if lvl is not None and 1 <= lvl <= 6:
            hcfg = headings_cfg[lvl]
            if hcfg["enabled"]:
                p_el = para._element
                pPr = _get_or_create_child(p_el, "w:pPr", insert_first=True)
                if is_fake and promote_fake:
                    ol = _get_or_create_child(pPr, "w:outlineLvl", rank_map=_PPR_RANK)
                    ol.set(qn("w:val"), str(lvl - 1))
                    fake_promoted += 1

                _apply_ppr_layout(
                    pPr,
                    hcfg["align"],
                    hcfg["space_before"],
                    hcfg["space_after"],
                    cfg["line_rule"],
                    cfg["line_value"],
                    clear_indent=cfg["clear_heading_indent"],
                    has_num=(num_key is not None),
                    has_visual_obj=_paragraph_has_visual_object(para),
                )
                p_rPr = _get_or_create_child(pPr, "w:rPr", rank_map=_PPR_RANK)
                _apply_rpr_style(
                    p_rPr,
                    hcfg["cn_font"],
                    hcfg["en_font"],
                    hcfg["size_pt"],
                    hcfg["bold"],
                    hcfg["italic"],
                    hcfg["color"],
                )
                _format_paragraph_runs(
                    p_el,
                    hcfg["cn_font"],
                    hcfg["en_font"],
                    hcfg["size_pt"],
                    hcfg["bold"],
                    hcfg["italic"],
                    hcfg["color"],
                )
                heading_counts[lvl] += 1
                if num_key is not None:
                    heading_num_usage.setdefault(num_key, set()).add(lvl)
            else:
                if num_key is not None:
                    non_heading_num_usage.add(num_key)
        elif lvl is not None and lvl >= 7:
            # Heading 7~9 保持原大纲级别，绝不降级当正文或假标题破坏
            if num_key is not None:
                non_heading_num_usage.add(num_key)
        else:
            if num_key is not None:
                non_heading_num_usage.add(num_key)
            if body_cfg["enabled"] and para._element not in toc_els:
                p_el = para._element
                pPr = _get_or_create_child(p_el, "w:pPr", insert_first=True)
                _apply_ppr_layout(
                    pPr,
                    body_cfg["align"],
                    body_cfg["space_before"],
                    body_cfg["space_after"],
                    body_cfg["line_rule"],
                    body_cfg["line_value"],
                    first_line_chars=body_cfg["first_line_chars"],
                    ref_size_pt=body_cfg["size_pt"],
                    has_num=(num_key is not None),
                    has_visual_obj=_paragraph_has_visual_object(para),
                )
                p_rPr = _get_or_create_child(pPr, "w:rPr", rank_map=_PPR_RANK)
                _apply_rpr_style(
                    p_rPr,
                    body_cfg["cn_font"],
                    body_cfg["en_font"],
                    body_cfg["size_pt"],
                    body_cfg["bold"],
                    body_cfg["italic"],
                    body_cfg["color"],
                )
                _format_paragraph_runs(
                    p_el,
                    body_cfg["cn_font"],
                    body_cfg["en_font"],
                    body_cfg["size_pt"],
                    body_cfg["bold"],
                    body_cfg["italic"],
                    body_cfg["color"],
                )
                body_count += 1

    # 遍历所有表格（含嵌套表格）：始终登记表格内列表编号防止误同步，启用 tables 时同步规整表格字体与标书级布局
    width_map = _build_body_section_width_map(doc)
    table_layout_count = 0

    def _walk_tables(tbl_list, parent_usable_twips: Optional[int] = None):
        nonlocal table_para_count, table_layout_count
        for tbl in tbl_list:
            if bridge.is_cancelled():
                raise InterruptedError("任务已由用户中止")
            usable_twips = parent_usable_twips if parent_usable_twips is not None else width_map.get(tbl._tbl, 9026)
            if tables_cfg["enabled"] and (
                tables_cfg.get("repeat_header")
                or tables_cfg.get("prevent_row_split")
                or tables_cfg.get("autofit_width")
            ):
                _apply_table_layout_rules(tbl, tables_cfg, usable_twips)
                table_layout_count += 1
            seen_cells = set()
            for row_idx, row in enumerate(tbl.rows):
                is_hdr = row_idx == 0 and tables_cfg["bold_header"]
                for cell in row.cells:
                    tc = cell._tc
                    if tc in seen_cells:
                        continue
                    seen_cells.add(tc)
                    for para in cell.paragraphs:
                        t_num = _extract_para_num_key(para, num_to_abstract, style_to_ilvl)
                        if t_num is not None:
                            non_heading_num_usage.add(t_num)
                        if not tables_cfg["enabled"]:
                            continue
                        if not _extract_visible_para_text(para._element).strip():
                            continue
                        p_el = para._element
                        pPr = _get_or_create_child(p_el, "w:pPr", insert_first=True)
                        p_rPr = _get_or_create_child(pPr, "w:rPr", rank_map=_PPR_RANK)
                        _apply_rpr_style(
                            p_rPr,
                            tables_cfg["cn_font"],
                            tables_cfg["en_font"],
                            tables_cfg["size_pt"],
                            True if is_hdr else None,
                            None,
                            tables_cfg["color"],
                        )
                        _format_paragraph_runs(
                            p_el,
                            tables_cfg["cn_font"],
                            tables_cfg["en_font"],
                            tables_cfg["size_pt"],
                            True if is_hdr else None,
                            None,
                            tables_cfg["color"],
                        )
                        table_para_count += 1
                    if cell.tables:
                        cell_usable = usable_twips
                        tcPr = tc.find(qn("w:tcPr"))
                        tcW = tcPr.find(qn("w:tcW")) if tcPr is not None else None
                        if tcW is not None and (tcW.get(qn("w:type")) or "dxa").lower() == "dxa":
                            try:
                                cw = int(tcW.get(qn("w:w")) or 0)
                                if cw > 480:
                                    cell_usable = min(usable_twips, max(480, cw - 220))
                            except ValueError:
                                pass
                        _walk_tables(cell.tables, parent_usable_twips=cell_usable)

    if doc.tables:
        _walk_tables(doc.tables)

    images_resized = _format_document_images(doc, cfg.get("images", {}), width_map)
    hf_applied = _apply_header_footer(doc, cfg.get("header_footer", {}))

    _sync_heading_styles_and_numbering(
        doc,
        cfg,
        n_root,
        num_to_abstract,
        heading_num_usage,
        non_heading_num_usage,
    )
    doc.save(str(dst_docx))

    return {
        "heading_counts": heading_counts,
        "total_headings": sum(heading_counts.values()),
        "fake_promoted": fake_promoted,
        "body_count": body_count,
        "table_para_count": table_para_count,
        "table_layout_count": table_layout_count,
        "images_resized": images_resized,
        "hf_applied": hf_applied,
    }


def _collect_folder_word_files(folder: Path) -> List[Path]:
    return sorted(
        [
            f for f in folder.iterdir()
            if f.is_file()
            and f.suffix.lower() in (".docx", ".doc")
            and not f.name.startswith("~$")
            and "_流水线产出" not in f.stem
            and not _BLANKBAK_RE.search(f.stem)
            and not _FORMATTED_RE.search(f.stem)
        ],
        key=lambda x: _natural_key(x.name),
    )


@bridge.expose
def preview_word_format(target_path: str, detect_fake_headings: bool = False) -> Dict[str, Any]:
    """快速扫描单个 .docx 或文件夹内首个 .docx 的多级标题命中清单，便于排版前确认。"""
    if not DOCX_AVAILABLE:
        return {"status": "error", "msg": "缺少 python-docx 依赖，无法预览标题结构"}
    if not target_path or not str(target_path).strip():
        return {"status": "error", "msg": "请先选择 Word 文档或包含 Word 文档的文件夹"}

    p = Path(str(target_path).strip()).resolve()
    if not p.exists():
        return {"status": "error", "msg": "指定的路径不存在"}

    sample_file: Optional[Path] = None
    doc_count = 1
    if p.is_file():
        if p.suffix.lower() == ".doc":
            return {
                "status": "success",
                "msg": "旧版 .doc 执行排版时将自动安全升级为 .docx 后处理（暂不支持免 COM 极速预览）",
                "data": {"file_name": p.name, "doc_count": 1, "legacy_doc": True, "counts": {}, "samples": []},
            }
        if p.suffix.lower() != ".docx":
            return {"status": "error", "msg": "仅支持预览 .docx / .doc Word 文档"}
        sample_file = p
    elif p.is_dir():
        docs = _collect_folder_word_files(p)
        if not docs:
            return {"status": "error", "msg": "文件夹中未找到可排版的 Word 文档"}
        doc_count = len(docs)
        docx_list = [f for f in docs if f.suffix.lower() == ".docx"]
        if not docx_list:
            return {
                "status": "success",
                "msg": f"共发现 {doc_count} 份旧版 .doc，执行排版时将自动安全升级为 .docx 后处理",
                "data": {"file_name": docs[0].name, "doc_count": doc_count, "legacy_doc": True, "counts": {}, "samples": []},
            }
        sample_file = docx_list[0]
    else:
        return {"status": "error", "msg": "无效的路径类型"}

    try:
        doc = _open_docx_document(sample_file)
        detect_fake = _parse_bool(detect_fake_headings, False)
        all_paras = list(doc.paragraphs)
        toc_els = _compute_toc_paragraph_set(all_paras)
        counts: Dict[str, int] = {str(i): 0 for i in range(1, 7)}
        fake_count = 0
        body_paras = 0
        samples: List[Dict[str, Any]] = []

        for para in all_paras:
            txt = re.sub(r"\s+", " ", _extract_visible_para_text(para._element).strip())
            if not txt:
                continue
            lvl = _get_true_outline_level(para, toc_els=toc_els)
            is_fake = False
            if lvl is None and detect_fake:
                lvl = _detect_fake_heading_level(para, toc_els=toc_els)
                is_fake = lvl is not None
            if lvl is not None and 1 <= lvl <= 6:
                counts[str(lvl)] += 1
                if is_fake:
                    fake_count += 1
                if len(samples) < 30:
                    samples.append({"level": lvl, "text": txt[:60], "is_fake": is_fake})
            elif lvl is None and para._element not in toc_els:
                body_paras += 1

        total_h = sum(counts.values())
        return {
            "status": "success",
            "msg": f"扫描完成（{sample_file.name}）：识别到 {total_h} 个多级标题，{body_paras} 段正文",
            "data": {
                "file_name": sample_file.name,
                "doc_count": doc_count,
                "legacy_doc": False,
                "counts": counts,
                "total_headings": total_h,
                "fake_count": fake_count,
                "body_paras": body_paras,
                "table_count": len(doc.tables),
                "samples": samples,
            },
        }
    except Exception as exc:
        return {"status": "error", "msg": f"扫描 Word 文档失败: {exc}"}


@bridge.expose
def run_word_format(target_path: str, config: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """批量对单个 Word 文档或文件夹内全部 Word 文档执行多级标题 / 正文 / 表格排版规整。"""
    if not DOCX_AVAILABLE:
        return {"status": "error", "msg": "缺少 python-docx 依赖，无法执行 Word 排版"}
    if not target_path or not str(target_path).strip():
        return {"status": "error", "msg": "请选择要排版的 Word 文档或文件夹"}

    try:
        cfg = _normalize_config(config)
    except ValueError as ve:
        return {"status": "error", "msg": str(ve)}

    any_heading_enabled = any(h["enabled"] for h in cfg["headings"].values())
    if (
        not any_heading_enabled
        and not cfg["body"]["enabled"]
        and not cfg["tables"]["enabled"]
        and not cfg["images"]["enabled"]
        and not cfg["header_footer"]["enabled"]
        and not cfg["update_fields"]
    ):
        return {"status": "error", "msg": "请至少启用 1 项排版规整规则（标题 / 正文 / 表格 / 图片 / 页眉页码 / 刷新目录）"}

    p = Path(str(target_path).strip()).resolve()
    if not p.exists():
        return {"status": "error", "msg": "指定的文件或文件夹不存在"}

    if p.is_file():
        if p.suffix.lower() not in (".docx", ".doc"):
            return {"status": "error", "msg": "仅支持 .docx 或 .doc 格式的 Word 文档"}
        targets = [p]
        is_folder = False
        out_dir = p.parent
    elif p.is_dir():
        targets = _collect_folder_word_files(p)
        if not targets:
            return {"status": "error", "msg": "文件夹中未找到可排版的 Word 文档"}
        is_folder = True
        out_dir = None
    else:
        return {"status": "error", "msg": "无效的路径类型"}

    preset_label = WORD_FORMAT_PRESETS.get(cfg["preset"], {}).get("label", cfg["preset"])
    bridge.update_terminal(f"▶ 启动 Word 排版规整（{len(targets)} 份文档 · 基准方案：{preset_label}）")

    tmp_base = p.parent if p.is_file() else p
    succeeded = 0
    failed: List[str] = []
    total_headings_all = 0
    total_fake_all = 0
    total_body_all = 0
    total_tbl_all = 0
    total_img_all = 0
    last_published: Optional[Path] = None
    batch_out_dir: Optional[Path] = None

    try:
        with tempfile.TemporaryDirectory(prefix=".wfmt_", dir=str(tmp_base), ignore_cleanup_errors=True) as tmp_root:
            tmp_dir = Path(tmp_root)
            for idx, item in enumerate(targets, 1):
                if bridge.is_cancelled():
                    return {
                        "status": "cancelled",
                        "msg": f"排版任务已中止（已完成 {succeeded}/{len(targets)} 份）",
                        "data": {"output_path": str(batch_out_dir or last_published or p)},
                    }

                bridge.update_progress(idx - 1, len(targets), f"排版 ({idx}/{len(targets)}): {item.name}")
                bridge.update_terminal(f"[*] 正在规整 ({idx}/{len(targets)}): {item.name}")

                try:
                    work_src = item
                    if item.suffix.lower() == ".doc":
                        bridge.update_terminal("  ├─ 检测到旧版 .doc，正在经 Word COM 安全升级为 .docx...")
                        upgraded = tmp_dir / f"up_{idx:03d}.docx"
                        _upgrade_legacy_doc_to_docx(item, upgraded)
                        work_src = upgraded

                    staged_out = tmp_dir / f"out_{idx:03d}.docx"
                    stats = _format_single_docx(work_src, staged_out, cfg)
                    if cfg["update_fields"]:
                        bridge.update_terminal("  ├─ 正在调用 Word / WPS 刷新目录与全部域...")
                        ok_ref, ref_reason = _refresh_docx_fields_com(staged_out)
                        if not ok_ref:
                            if ref_reason == "unavailable":
                                bridge.update_terminal("  ├─ [!] 未检测到可用 Word / WPS COM，跳过自动刷新目录（样式规整已保留）")
                            else:
                                bridge.update_terminal(f"  ├─ [!] COM 刷新目录失败，已回退保留样式规整结果：{ref_reason}")

                    if is_folder:
                        if batch_out_dir is None:
                            batch_out_dir = new_output_directory(p / "已排版")
                        desired = batch_out_dir / f"{item.stem}.docx"
                    else:
                        desired = out_dir / f"{item.stem}_已排版.docx"

                    published = publish_output(staged_out, desired)
                    last_published = published
                    succeeded += 1
                    total_headings_all += stats["total_headings"]
                    total_fake_all += stats["fake_promoted"]
                    total_body_all += stats["body_count"]
                    total_tbl_all += stats["table_para_count"]
                    total_img_all += stats.get("images_resized", 0)

                    detail_parts = [f"标题 {stats['total_headings']} 处"]
                    if stats["fake_promoted"] > 0:
                        detail_parts.append(f"补大纲 {stats['fake_promoted']} 处")
                    if stats["body_count"] > 0:
                        detail_parts.append(f"正文 {stats['body_count']} 段")
                    if stats["table_para_count"] > 0:
                        detail_parts.append(f"表格 {stats['table_para_count']} 段")
                    if stats.get("images_resized", 0) > 0:
                        detail_parts.append(f"图片缩放 {stats['images_resized']} 张")
                    if stats.get("hf_applied"):
                        detail_parts.append("页眉页码已规范")
                    bridge.update_terminal(f"  └─ [√] {published.name}（{'，'.join(detail_parts)}）")
                except InterruptedError:
                    return {
                        "status": "cancelled",
                        "msg": f"排版任务已中止（已完成 {succeeded}/{len(targets)} 份）",
                        "data": {"output_path": str(batch_out_dir or last_published or p)},
                    }
                except Exception as file_err:
                    failed.append(f"{item.name}: {file_err}")
                    bridge.update_terminal(f"  └─ [x] 失败 ({item.name}): {file_err}")
                    if not is_folder:
                        return {"status": "error", "msg": str(file_err)}

                bridge.update_progress(idx, len(targets), f"已完成 {idx}/{len(targets)}")
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}

    if succeeded == 0:
        return {"status": "error", "msg": f"全部排版失败：{failed[0] if failed else '未知错误'}"}

    summary_parts = [f"规整标题 {total_headings_all} 处"]
    if total_fake_all > 0:
        summary_parts.append(f"补大纲 {total_fake_all} 处")
    if total_body_all > 0:
        summary_parts.append(f"正文 {total_body_all} 段")
    if total_tbl_all > 0:
        summary_parts.append(f"表格 {total_tbl_all} 段")
    if total_img_all > 0:
        summary_parts.append(f"图片缩放 {total_img_all} 张")

    if not is_folder and last_published is not None:
        return {
            "status": "success",
            "msg": f"排版完成：{last_published.name}（{'，'.join(summary_parts)}）",
            "data": {
                "output_path": str(last_published),
                "total_headings": total_headings_all,
                "fake_promoted": total_fake_all,
                "body_count": total_body_all,
                "table_para_count": total_tbl_all,
            },
        }

    out_ref = str(batch_out_dir or p)
    if failed:
        return {
            "status": "partial",
            "msg": f"批量排版部分完成：成功 {succeeded}/{len(targets)} 份，失败 {len(failed)} 份（{'，'.join(summary_parts)}）",
            "data": {"output_path": out_ref},
        }
    return {
        "status": "success",
        "msg": f"批量排版完成：共处理 {succeeded} 份（{'，'.join(summary_parts)}）-> {batch_out_dir.name if batch_out_dir else p.name}",
        "data": {"output_path": out_ref},
    }
