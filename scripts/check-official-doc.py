#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "python-docx>=1.1.0",
#   "pypdf>=5.0.0",
# ]
# ///
"""Chinese official document compliance checker, generator, and auto-fixer.

Supports GB/T 9704-2012 (gov) and enterprise/SOE (soe) presets with optional JSON
profile overrides, DOCX/PDF auditing, compliant DOCX generation/reformatting, and
multi-engine PDF export (LibreOffice -> Windows Word COM -> PyMuPDF fallback).
"""

from __future__ import annotations

import argparse
import copy
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import warnings
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

# Ensure UTF-8 stdout/stderr on Windows terminals.
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def _require_docx():
    try:
        import docx  # noqa: F401
        from docx import Document
        from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
        from docx.oxml import OxmlElement, parse_xml
        from docx.oxml.ns import nsdecls, qn
        from docx.shared import Mm, Pt, RGBColor

        return {
            "Document": Document,
            "WD_ALIGN_PARAGRAPH": WD_ALIGN_PARAGRAPH,
            "WD_LINE_SPACING": WD_LINE_SPACING,
            "OxmlElement": OxmlElement,
            "parse_xml": parse_xml,
            "nsdecls": nsdecls,
            "qn": qn,
            "Mm": Mm,
            "Pt": Pt,
            "RGBColor": RGBColor,
        }
    except ImportError as exc:
        print(
            "缺少依赖 python-docx。请先运行：pip install -r requirements.txt（或 pip install python-docx）",
            file=sys.stderr,
        )
        raise SystemExit(2) from exc


def _import_pymupdf():
    try:
        import pymupdf  # type: ignore

        return pymupdf
    except ImportError:
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                import fitz  # type: ignore

                return fitz
        except ImportError:
            return None


def _import_pypdf():
    try:
        import pypdf  # type: ignore

        return pypdf
    except ImportError:
        return None


# ---------------------------------------------------------------------------
# Presets & font family canonicalization
# ---------------------------------------------------------------------------

FONT_FAMILY_ALIASES: dict[str, set[str]] = {
    "fangsong": {
        "仿宋_gb2312",
        "仿宋",
        "fangsong",
        "fangsong_gb2312",
        "stfangsong",
        "华文仿宋",
        "仿宋_gbk",
        "仿宋gb2312",
    },
    "heiti": {
        "黑体",
        "simhei",
        "stheiti",
        "heiti",
        "noto sans cjk sc",
        "source han sans sc",
        "思源黑体",
        "方正黑体简体",
    },
    "kaiti": {
        "楷体_gb2312",
        "楷体",
        "kaiti",
        "kaiti_gb2312",
        "stkaiti",
        "华文楷体",
        "楷体_gbk",
        "楷体gb2312",
    },
    "songti": {
        "方正小标宋简体",
        "方正小标宋_gbk",
        "小标宋",
        "宋体",
        "simsun",
        "stsong",
        "nsimsun",
        "新宋体",
        "noto serif cjk sc",
        "source han serif sc",
        "思源宋体",
        "华文中宋",
    },
    "yahei": {
        "微软雅黑",
        "microsoft yahei",
        "pingfang sc",
    },
}


PRESETS: dict[str, dict[str, Any]] = {
    "gov": {
        "label": "党政机关公文规范（GB/T 9704-2012）",
        "page_mm": {"width": 210.0, "height": 297.0, "tolerance": 2.0},
        "margins_mm": {
            "top": 37.0,
            "bottom": 35.0,
            "left": 28.0,
            "right": 26.0,
            "tolerance": 1.5,
        },
        "title": {
            "font_name": "方正小标宋简体",
            "fallback_font_name": "宋体",
            "allowed_families": ["songti"],
            "size_pt": 22.0,
            "size_min_pt": 20.0,
            "size_max_pt": 24.0,
            "bold": False,
            "line_spacing_pt": 33.0,
            "alignment": "center",
        },
        "body": {
            "font_name": "仿宋_GB2312",
            "fallback_font_name": "仿宋",
            "western_font": "Times New Roman",
            "allowed_families": ["fangsong"],
            "size_pt": 16.0,
            "size_min_pt": 15.0,
            "size_max_pt": 16.5,
            "line_spacing_pt": 28.5,
            "line_spacing_min_pt": 27.5,
            "line_spacing_max_pt": 30.0,
            "allow_multiple_line_spacing": False,
            "first_line_indent_chars": 2.0,
            "first_line_indent_min_pt": 26.0,
            "first_line_indent_max_pt": 38.0,
        },
        "headings": {
            "l1": {
                "font_name": "黑体",
                "allowed_families": ["heiti"],
                "size_pt": 16.0,
                "bold": False,
            },
            "l2": {
                "font_name": "楷体_GB2312",
                "fallback_font_name": "楷体",
                "allowed_families": ["kaiti"],
                "size_pt": 16.0,
                "bold": False,
            },
            "l3": {
                "font_name": "仿宋_GB2312",
                "fallback_font_name": "仿宋",
                "allowed_families": ["fangsong"],
                "size_pt": 16.0,
                "bold": True,
            },
            "l4": {
                "font_name": "仿宋_GB2312",
                "fallback_font_name": "仿宋",
                "allowed_families": ["fangsong"],
                "size_pt": 16.0,
                "bold": False,
            },
        },
        "sign_off": {
            "require_right_aligned": True,
            "date_no_zero_pad": True,
        },
        "page_number": {
            "required": True,
            "font_name": "宋体",
            "size_pt": 14.0,
        },
    },
    "soe": {
        "label": "国企 / 企业通用公文规范",
        "page_mm": {"width": 210.0, "height": 297.0, "tolerance": 2.0},
        "margins_mm": {
            "top": 25.4,
            "bottom": 25.4,
            "left": 28.0,
            "right": 26.0,
            "tolerance": 6.0,
        },
        "title": {
            "font_name": "黑体",
            "fallback_font_name": "宋体",
            "allowed_families": ["heiti", "songti", "yahei"],
            "size_pt": 20.0,
            "size_min_pt": 18.0,
            "size_max_pt": 24.0,
            "bold": True,
            "line_spacing_pt": 30.0,
            "alignment": "center",
        },
        "body": {
            "font_name": "仿宋",
            "fallback_font_name": "宋体",
            "western_font": "Times New Roman",
            "allowed_families": ["fangsong", "songti", "yahei"],
            "size_pt": 15.0,
            "size_min_pt": 12.0,
            "size_max_pt": 16.5,
            "line_spacing_pt": 26.0,
            "line_spacing_min_pt": 22.0,
            "line_spacing_max_pt": 30.0,
            "allow_multiple_line_spacing": True,
            "first_line_indent_chars": 2.0,
            "first_line_indent_min_pt": 20.0,
            "first_line_indent_max_pt": 38.0,
        },
        "headings": {
            "l1": {
                "font_name": "黑体",
                "allowed_families": ["heiti", "songti", "yahei"],
                "size_pt": 15.0,
                "bold": True,
            },
            "l2": {
                "font_name": "楷体",
                "fallback_font_name": "楷体",
                "allowed_families": ["kaiti", "heiti", "songti", "fangsong"],
                "size_pt": 15.0,
                "bold": True,
            },
            "l3": {
                "font_name": "仿宋",
                "fallback_font_name": "仿宋",
                "allowed_families": ["fangsong", "songti", "yahei"],
                "size_pt": 15.0,
                "bold": True,
            },
            "l4": {
                "font_name": "仿宋",
                "fallback_font_name": "仿宋",
                "allowed_families": ["fangsong", "songti", "yahei"],
                "size_pt": 15.0,
                "bold": False,
            },
        },
        "sign_off": {
            "require_right_aligned": True,
            "date_no_zero_pad": True,
        },
        "page_number": {
            "required": False,
            "font_name": "宋体",
            "size_pt": 12.0,
        },
    },
}


def deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    result = copy.deepcopy(base)
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(result.get(k), dict):
            result[k] = deep_merge(result[k], v)
        else:
            result[k] = copy.deepcopy(v)
    return result


def load_profile(preset_name: str, profile_path: str | None) -> dict[str, Any]:
    if preset_name not in PRESETS:
        raise ValueError(f"未知预设：{preset_name}（可选：gov, soe）")
    cfg = copy.deepcopy(PRESETS[preset_name])
    if profile_path:
        p = Path(profile_path)
        if not p.exists():
            raise FileNotFoundError(f"自定义规范文件不存在：{profile_path}")
        custom = json.loads(p.read_text(encoding="utf-8"))
        cfg = deep_merge(cfg, custom)
        cfg["label"] = f"{cfg['label']} + 自定义覆盖({p.name})"
    return cfg


def font_matches_families(font_name: str | None, allowed_families: list[str]) -> bool:
    if not font_name:
        return False
    norm = font_name.strip().lower()
    for fam in allowed_families:
        aliases = FONT_FAMILY_ALIASES.get(fam, set())
        if norm in aliases:
            return True
        # Substring heuristic for localized / vendor prefixed variants
        if fam == "fangsong" and ("仿宋" in norm or "fangsong" in norm):
            return True
        if fam == "kaiti" and ("楷体" in norm or "kaiti" in norm):
            return True
        if fam == "heiti" and ("黑体" in norm or "simhei" in norm or "heiti" in norm):
            return True
        if fam == "songti" and ("宋" in norm or "simsun" in norm or "song" in norm):
            return True
        if fam == "yahei" and ("雅黑" in norm or "yahei" in norm):
            return True
    return False


# ---------------------------------------------------------------------------
# Chinese numeral & heading / date detection helpers
# ---------------------------------------------------------------------------

CN_NUM_MAP = {
    "零": 0,
    "〇": 0,
    "一": 1,
    "二": 2,
    "三": 3,
    "四": 4,
    "五": 5,
    "六": 6,
    "七": 7,
    "八": 8,
    "九": 9,
    "十": 10,
}

CN_DIGITS = "一二三四五六七八九十"


def cn_to_int(text: str) -> int | None:
    text = text.strip()
    if not text:
        return None
    if text == "十":
        return 10
    if len(text) == 1 and text in CN_NUM_MAP:
        return CN_NUM_MAP[text]
    if "十" in text:
        parts = text.split("十", 1)
        tens = 1 if parts[0] == "" else CN_NUM_MAP.get(parts[0], 0)
        ones = 0 if parts[1] == "" else CN_NUM_MAP.get(parts[1], 0)
        if tens > 0:
            return tens * 10 + ones
    return None


def int_to_cn(n: int) -> str:
    chars = ["", "一", "二", "三", "四", "五", "六", "七", "八", "九"]
    if 1 <= n <= 9:
        return chars[n]
    if n == 10:
        return "十"
    if 11 <= n <= 19:
        return "十" + chars[n - 10]
    if 20 <= n <= 99:
        t, o = divmod(n, 10)
        return chars[t] + "十" + chars[o]
    return str(n)


RE_L1_VALID = re.compile(r"^([一二三四五六七八九十]{1,3})、\S")
RE_L1_BAD = re.compile(r"^([一二三四五六七八九十]{1,3})([\.\．]\s*|\s+)(\S.*)$")

RE_L2_VALID = re.compile(r"^（([一二三四五六七八九十]{1,3})）(?![、，,])\S")
RE_L2_BAD_HALF = re.compile(r"^\(([一二三四五六七八九十]{1,3})\)")
RE_L2_BAD_DUNHAO = re.compile(r"^（([一二三四五六七八九十]{1,3})）[、，,]\s*")

RE_L3_VALID = re.compile(r"^(\d{1,2})\.(?!\d)\s*\S")
RE_L3_BAD = re.compile(r"^(\d{1,2})[、．]\s*(\S.*)$")

RE_L4_VALID = re.compile(r"^（(\d{1,2})）(?![、，,])\S")
RE_L4_BAD_HALF = re.compile(r"^\((\d{1,2})\)")
RE_L4_BAD_DUNHAO = re.compile(r"^（(\d{1,2})）[、，,]\s*")

RE_DATE_VALID = re.compile(r"^(\d{4})年([1-9]|1[0-2])月([1-9]|[12]\d|3[01])日$")
RE_DATE_ZERO_PAD = re.compile(r"^(\d{4})年(0\d|1[0-2])月(0\d|[12]\d|3[01])日$")
RE_DATE_ISO = re.compile(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$")
RE_DATE_CN_YEAR = re.compile(r"^[二三][〇零一二三四五六七八九]{3}年.+日$")

RE_DOC_NUMBER = re.compile(r"^.+〔\d{4}〕\d+号$|^.+\[\d{4}\]\d+号$")


@dataclass
class HeadingMatch:
    level: int  # 1..4
    number: int | None
    valid_format: bool
    issue: str | None = None


def classify_heading(text: str) -> HeadingMatch | None:
    s = text.strip()
    if not s or len(s) > 120:
        # L3/L4 can sometimes be inline lead-ins in paragraphs; check prefix even if longer
        pass

    # Level 1
    m = RE_L1_VALID.match(s)
    if m:
        return HeadingMatch(1, cn_to_int(m.group(1)), True)
    m = RE_L1_BAD.match(s)
    if m:
        return HeadingMatch(
            1,
            cn_to_int(m.group(1)),
            False,
            f"一级标题序号应使用全角顿号「{m.group(1)}、」，当前误用「{m.group(1)}{m.group(2)}」",
        )

    # Level 2
    m = RE_L2_BAD_DUNHAO.match(s)
    if m:
        return HeadingMatch(
            2,
            cn_to_int(m.group(1)),
            False,
            f"二级标题「（{m.group(1)}）」后不应添加顿号或逗号",
        )
    m = RE_L2_VALID.match(s)
    if m:
        return HeadingMatch(2, cn_to_int(m.group(1)), True)
    m = RE_L2_BAD_HALF.match(s)
    if m:
        return HeadingMatch(
            2,
            cn_to_int(m.group(1)),
            False,
            f"二级标题应使用全角括号「（{m.group(1)}）」，当前使用了半角括号",
        )

    # Level 3 (avoid matching decimals like 1.5亿元 or 2026.12)
    m = RE_L3_VALID.match(s)
    if m:
        num = int(m.group(1))
        if 1 <= num <= 30:
            return HeadingMatch(3, num, True)
    m = RE_L3_BAD.match(s)
    if m:
        num = int(m.group(1))
        if 1 <= num <= 30:
            return HeadingMatch(
                3,
                num,
                False,
                f"三级标题序号应使用半角圆点「{num}.」，当前误用全角顿号或全角点",
            )

    # Level 4
    m = RE_L4_BAD_DUNHAO.match(s)
    if m:
        return HeadingMatch(
            4,
            int(m.group(1)),
            False,
            f"四级标题「（{m.group(1)}）」后不应添加顿号或逗号",
        )
    m = RE_L4_VALID.match(s)
    if m:
        return HeadingMatch(4, int(m.group(1)), True)
    m = RE_L4_BAD_HALF.match(s)
    if m:
        return HeadingMatch(
            4,
            int(m.group(1)),
            False,
            f"四级标题应使用全角括号「（{m.group(1)}）」，当前使用了半角括号",
        )

    return None


def normalize_heading_text(text: str) -> tuple[str, int | None]:
    """Fix malformed heading punctuation/brackets and return (fixed_text, level)."""
    s = text.strip()
    m = RE_L1_BAD.match(s)
    if m:
        return f"{m.group(1)}、{m.group(3).lstrip()}", 1
    if RE_L1_VALID.match(s):
        return s, 1

    m = RE_L2_BAD_DUNHAO.match(s)
    if m:
        return f"（{m.group(1)}）{s[m.end():].lstrip()}", 2
    m = RE_L2_BAD_HALF.match(s)
    if m:
        rest = re.sub(r"^[、，,\s]+", "", s[m.end():])
        return f"（{m.group(1)}）{rest}", 2
    if RE_L2_VALID.match(s):
        return s, 2

    m = RE_L3_BAD.match(s)
    if m and 1 <= int(m.group(1)) <= 30:
        return f"{int(m.group(1))}.{m.group(2).lstrip()}", 3
    if RE_L3_VALID.match(s):
        # Clean extra spaces after "1."
        m2 = re.match(r"^(\d{1,2})\.\s*(.+)$", s)
        if m2 and 1 <= int(m2.group(1)) <= 30:
            return f"{int(m2.group(1))}.{m2.group(2)}", 3

    m = RE_L4_BAD_DUNHAO.match(s)
    if m:
        return f"（{int(m.group(1))}）{s[m.end():].lstrip()}", 4
    m = RE_L4_BAD_HALF.match(s)
    if m:
        rest = re.sub(r"^[、，,\s]+", "", s[m.end():])
        return f"（{int(m.group(1))}）{rest}", 4
    if RE_L4_VALID.match(s):
        return s, 4

    return s, None


def normalize_date_str(text: str) -> str:
    s = text.strip()
    m = RE_DATE_VALID.match(s)
    if m:
        return f"{int(m.group(1))}年{int(m.group(2))}月{int(m.group(3))}日"
    m = RE_DATE_ZERO_PAD.match(s)
    if m:
        return f"{int(m.group(1))}年{int(m.group(2))}月{int(m.group(3))}日"
    m = RE_DATE_ISO.match(s)
    if m:
        return f"{int(m.group(1))}年{int(m.group(2))}月{int(m.group(3))}日"
    return s


def is_any_date(text: str) -> tuple[bool, bool, str | None]:
    """Return (is_date, is_valid_gov_format, issue_message)."""
    s = text.strip()
    if RE_DATE_VALID.match(s):
        return True, True, None
    if RE_DATE_ZERO_PAD.match(s):
        return True, False, f"成文日期「{s}」月/日不应补零，应为「{normalize_date_str(s)}」"
    if RE_DATE_ISO.match(s):
        return True, False, f"成文日期「{s}」不应使用连字符/斜杠格式，应为「{normalize_date_str(s)}」"
    if RE_DATE_CN_YEAR.match(s):
        return True, False, f"GB/T 9704-2012 规定成文日期应使用阿拉伯数字（如 2026年12月2日），当前为「{s}」"
    return False, False, None


# ---------------------------------------------------------------------------
# OOXML inspection helpers for python-docx
# ---------------------------------------------------------------------------


def _get_rpr_font_name(rpr, qn) -> str | None:
    if rpr is None:
        return None
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        return None
    for attr in ("w:eastAsia", "w:ascii", "w:hAnsi", "w:cs"):
        val = rfonts.get(qn(attr))
        if val:
            return val
    return None


def _get_rpr_size_pt(rpr, qn) -> float | None:
    if rpr is None:
        return None
    sz = rpr.find(qn("w:sz"))
    if sz is not None:
        val = sz.get(qn("w:val"))
        if val and val.isdigit():
            return int(val) / 2.0
    return None


def _get_rpr_bold(rpr, qn) -> bool | None:
    if rpr is None:
        return None
    b = rpr.find(qn("w:b"))
    if b is None:
        return None
    val = b.get(qn("w:val"))
    if val in ("0", "false", "False"):
        return False
    return True


def _get_doc_defaults(doc, qn) -> tuple[str | None, float | None]:
    styles_el = doc.styles.element
    doc_defaults = styles_el.find(qn("w:docDefaults"))
    if doc_defaults is None:
        return None, None
    rpr_def = doc_defaults.find(qn("w:rPrDefault"))
    if rpr_def is None:
        return None, None
    rpr = rpr_def.find(qn("w:rPr"))
    return _get_rpr_font_name(rpr, qn), _get_rpr_size_pt(rpr, qn)


def _resolve_style_chain_font(style, qn) -> tuple[str | None, float | None, bool | None]:
    font_name = None
    size_pt = None
    bold = None
    cur = style
    seen = set()
    while cur is not None and id(cur) not in seen:
        seen.add(id(cur))
        rpr = cur.element.find(qn("w:rPr"))
        if font_name is None:
            font_name = _get_rpr_font_name(rpr, qn)
        if size_pt is None:
            size_pt = _get_rpr_size_pt(rpr, qn)
        if bold is None:
            bold = _get_rpr_bold(rpr, qn)
        cur = getattr(cur, "base_style", None)
    return font_name, size_pt, bold


def get_effective_paragraph_typography(
    para, doc, qn
) -> dict[str, Any]:
    """Extract effective eastAsia font, font size (pt), bold, alignment, line spacing, and first-line indent."""
    def_font, def_size = _get_doc_defaults(doc, qn)
    st_font, st_size, st_bold = _resolve_style_chain_font(para.style, qn)

    # Also check paragraph-level pPr/rPr
    ppr = para._p.find(qn("w:pPr"))
    p_rpr = ppr.find(qn("w:rPr")) if ppr is not None else None
    p_font = _get_rpr_font_name(p_rpr, qn)
    p_size = _get_rpr_size_pt(p_rpr, qn)
    p_bold = _get_rpr_bold(p_rpr, qn)

    fonts: list[str] = []
    sizes: list[float] = []
    bolds: list[bool] = []
    for run in para.runs:
        if not run.text or not run.text.strip():
            continue
        rpr = run._r.find(qn("w:rPr"))
        rf = _get_rpr_font_name(rpr, qn) or run.font.name or p_font or st_font or def_font
        rs = (
            _get_rpr_size_pt(rpr, qn)
            or (run.font.size.pt if run.font.size else None)
            or p_size
            or st_size
            or def_size
        )
        rb = _get_rpr_bold(rpr, qn)
        if rb is None:
            rb = run.bold if run.bold is not None else (p_bold if p_bold is not None else (st_bold or False))
        if rf:
            fonts.append(rf)
        if rs is not None:
            sizes.append(round(float(rs), 2))
        bolds.append(bool(rb))

    primary_font = max(set(fonts), key=fonts.count) if fonts else (p_font or st_font or def_font)
    primary_size = max(set(sizes), key=sizes.count) if sizes else (p_size or st_size or def_size)
    is_bold = any(bolds) if bolds else bool(p_bold or st_bold)
    first_run_bold = bolds[0] if bolds else is_bold

    # Alignment
    align = para.alignment
    if align is None and para.style and para.style.paragraph_format:
        align = para.style.paragraph_format.alignment

    # Line spacing
    pf = para.paragraph_format
    ls = pf.line_spacing
    ls_rule = pf.line_spacing_rule
    if ls is None and para.style and para.style.paragraph_format:
        ls = para.style.paragraph_format.line_spacing
        ls_rule = para.style.paragraph_format.line_spacing_rule

    line_spacing_pt: float | None = None
    line_spacing_mult: float | None = None
    if ls is not None:
        if hasattr(ls, "pt"):
            line_spacing_pt = round(float(ls.pt), 2)
        elif isinstance(ls, (int, float)):
            # Multiple line spacing (e.g. 1.5)
            line_spacing_mult = round(float(ls), 2)

    # First-line indent (check both twips and firstLineChars!)
    indent_pt: float | None = None
    indent_chars: float | None = None
    if ppr is not None:
        ind = ppr.find(qn("w:ind"))
        if ind is not None:
            fl_chars = ind.get(qn("w:firstLineChars"))
            fl_twips = ind.get(qn("w:firstLine"))
            if fl_chars and fl_chars.lstrip("-").isdigit():
                indent_chars = int(fl_chars) / 100.0
            if fl_twips and fl_twips.lstrip("-").isdigit():
                indent_pt = round(int(fl_twips) / 20.0, 2)
    if indent_pt is None and pf.first_line_indent is not None:
        indent_pt = round(float(pf.first_line_indent.pt), 2)
    if indent_pt is None and indent_chars is None and para.style and para.style.paragraph_format:
        st_ind = para.style.paragraph_format.first_line_indent
        if st_ind is not None:
            indent_pt = round(float(st_ind.pt), 2)

    # Right indent / left indent for sign-off detection
    left_indent_pt = round(float(pf.left_indent.pt), 2) if pf.left_indent else 0.0

    return {
        "font": primary_font,
        "size_pt": primary_size,
        "bold": is_bold,
        "first_run_bold": first_run_bold,
        "alignment": align,
        "line_spacing_pt": line_spacing_pt,
        "line_spacing_mult": line_spacing_mult,
        "line_spacing_rule": ls_rule,
        "indent_pt": indent_pt,
        "indent_chars": indent_chars,
        "left_indent_pt": left_indent_pt,
    }


def _check_footer_has_page_number(doc, qn) -> bool:
    for sec in doc.sections:
        for footer in (sec.footer, sec.first_page_footer, sec.even_page_footer):
            if footer is None:
                continue
            xml_str = footer._element.xml
            if "PAGE" in xml_str:
                return True
            text = "".join(p.text for p in footer.paragraphs).strip()
            if re.search(r"[—\-]\s*\d+\s*[—\-]|第\s*\d+\s*页", text):
                return True
    return False


# ---------------------------------------------------------------------------
# Compliance Checking Engine (DOCX & PDF)
# ---------------------------------------------------------------------------


@dataclass
class CheckItem:
    item: str
    standard: str
    actual: str
    status: str  # PASS | WARN | FAIL | INFO
    suggestion: str = "无需修改"


def _status_summary(checks: list[CheckItem]) -> dict[str, Any]:
    counts = {"PASS": 0, "WARN": 0, "FAIL": 0, "INFO": 0}
    for c in checks:
        counts[c.status] = counts.get(c.status, 0) + 1
    return {
        "total": len(checks),
        "pass": counts["PASS"],
        "warn": counts["WARN"],
        "fail": counts["FAIL"],
        "info": counts["INFO"],
        "passed": counts["FAIL"] == 0,
    }


def _identify_roles(paragraphs_text: list[str], align_list: list[Any], WD_ALIGN_PARAGRAPH=None) -> dict[str, Any]:
    """Identify structural indices: title, recipient, headings, body, sign_off, date."""
    non_empty = [(i, t.strip()) for i, t in enumerate(paragraphs_text) if t.strip()]
    if not non_empty:
        return {"title_idx": None, "recipient_idx": None, "date_idx": None, "sign_off_idx": None, "body_indices": [], "heading_map": {}}

    # Skip optional issuer header / doc_number lines before main title
    start_pos = 0
    for k in range(min(3, len(non_empty))):
        idx, txt = non_empty[k]
        if RE_DOC_NUMBER.match(txt) or txt.endswith("文件"):
            start_pos = k + 1
        else:
            break
    if start_pos >= len(non_empty):
        start_pos = 0

    title_idx = non_empty[start_pos][0]
    recipient_idx: int | None = None
    if start_pos + 1 < len(non_empty):
        cand_idx, cand_txt = non_empty[start_pos + 1]
        if (cand_txt.endswith("：") or cand_txt.endswith(":")) and len(cand_txt) <= 50 and not classify_heading(cand_txt):
            recipient_idx = cand_idx

    # Identify date & sign_off near end of document (skip 抄送/附件 lines)
    date_idx: int | None = None
    sign_off_idx: int | None = None
    tail_candidates = [
        (idx, txt)
        for idx, txt in reversed(non_empty)
        if not txt.startswith(("抄送", "附件", "印发"))
    ][:8]

    for pos, (idx, txt) in enumerate(tail_candidates):
        is_d, _, _ = is_any_date(txt)
        if is_d:
            date_idx = idx
            # Sign-off is usually the immediately preceding non-empty paragraph
            if pos + 1 < len(tail_candidates):
                prev_idx, prev_txt = tail_candidates[pos + 1]
                if len(prev_txt) <= 40 and not classify_heading(prev_txt) and not prev_txt.endswith("。"):
                    sign_off_idx = prev_idx
            break

    special = {i for i in (title_idx, recipient_idx, date_idx, sign_off_idx) if i is not None}
    for k in range(start_pos):
        special.add(non_empty[k][0])

    heading_map: dict[int, HeadingMatch] = {}
    body_indices: list[int] = []
    for idx, txt in non_empty:
        if idx in special:
            continue
        if txt.startswith(("附件：", "附件:", "抄送：", "抄送:")):
            continue
        hm = classify_heading(txt)
        if hm is not None:
            heading_map[idx] = hm
        else:
            body_indices.append(idx)

    return {
        "title_idx": title_idx,
        "recipient_idx": recipient_idx,
        "date_idx": date_idx,
        "sign_off_idx": sign_off_idx,
        "body_indices": body_indices,
        "heading_map": heading_map,
    }


def _check_heading_sequence(heading_entries: list[tuple[int, str, HeadingMatch]]) -> list[str]:
    """Validate 4-level numbering hierarchy, punctuation, no skipped levels, sequential ordering."""
    issues: list[str] = []
    if not heading_entries:
        return issues

    last_level = 0
    counters = {1: 0, 2: 0, 3: 0, 4: 0}
    for idx, txt, hm in heading_entries:
        snippet = txt[:24] + ("…" if len(txt) > 24 else "")
        if not hm.valid_format and hm.issue:
            issues.append(f"第{idx + 1}段「{snippet}」：{hm.issue}")
        # Level skip check (e.g. L1 -> L3 without L2, or starting at L2)
        if hm.level > last_level + 1:
            issues.append(
                f"第{idx + 1}段「{snippet}」：标题层级跳级（从 {last_level} 级直接跳至 {hm.level} 级）"
            )
        # Reset deeper counters when moving up or advancing current level
        for deeper in range(hm.level + 1, 5):
            counters[deeper] = 0
        expected_num = counters[hm.level] + 1
        if hm.number is not None:
            if hm.number != expected_num:
                issues.append(
                    f"第{idx + 1}段「{snippet}」：第 {hm.level} 级序号不连续（期望第 {expected_num} 项，实际为 {hm.number}）"
                )
            counters[hm.level] = hm.number
        else:
            counters[hm.level] = expected_num
        last_level = hm.level
    return issues


def check_docx(path: Path, cfg: dict[str, Any]) -> dict[str, Any]:
    wx = _require_docx()
    Document = wx["Document"]
    WD_ALIGN_PARAGRAPH = wx["WD_ALIGN_PARAGRAPH"]
    qn = wx["qn"]

    doc = Document(str(path))
    checks: list[CheckItem] = []

    # 1. Paper size
    sec = doc.sections[0]
    w_mm = round(sec.page_width.mm, 1) if sec.page_width else 0.0
    h_mm = round(sec.page_height.mm, 1) if sec.page_height else 0.0
    p_cfg = cfg["page_mm"]
    size_ok = abs(w_mm - p_cfg["width"]) <= p_cfg["tolerance"] and abs(h_mm - p_cfg["height"]) <= p_cfg["tolerance"]
    checks.append(
        CheckItem(
            item="纸张尺寸",
            standard=f"A4（{p_cfg['width']:.0f}mm × {p_cfg['height']:.0f}mm）",
            actual=f"{w_mm:.1f}mm × {h_mm:.1f}mm",
            status="PASS" if size_ok else "FAIL",
            suggestion="无需修改" if size_ok else "请将页面纸张设置为标准 A4（210mm × 297mm）",
        )
    )

    # 2. Page margins
    m_cfg = cfg["margins_mm"]
    top_mm = round(sec.top_margin.mm, 1) if sec.top_margin else 0.0
    bot_mm = round(sec.bottom_margin.mm, 1) if sec.bottom_margin else 0.0
    left_mm = round(sec.left_margin.mm, 1) if sec.left_margin else 0.0
    right_mm = round(sec.right_margin.mm, 1) if sec.right_margin else 0.0
    tol = m_cfg["tolerance"]
    margin_diffs = []
    for label, actual_v, target_v in [
        ("上", top_mm, m_cfg["top"]),
        ("下", bot_mm, m_cfg["bottom"]),
        ("左", left_mm, m_cfg["left"]),
        ("右", right_mm, m_cfg["right"]),
    ]:
        if abs(actual_v - target_v) > tol:
            margin_diffs.append(f"{label}边距实测{actual_v}mm（标准{target_v}mm）")
    checks.append(
        CheckItem(
            item="页边距设置",
            standard=f"上{m_cfg['top']}mm / 下{m_cfg['bottom']}mm / 左{m_cfg['left']}mm / 右{m_cfg['right']}mm（±{tol}mm）",
            actual=f"上{top_mm}mm / 下{bot_mm}mm / 左{left_mm}mm / 右{right_mm}mm",
            status="PASS" if not margin_diffs else "FAIL",
            suggestion="无需修改" if not margin_diffs else "调整页边距：" + "；".join(margin_diffs),
        )
    )

    # Inspect paragraphs
    para_texts = [p.text for p in doc.paragraphs]
    para_meta = [get_effective_paragraph_typography(p, doc, qn) for p in doc.paragraphs]
    roles = _identify_roles(para_texts, [m["alignment"] for m in para_meta], WD_ALIGN_PARAGRAPH)

    # 3. Main title
    t_cfg = cfg["title"]
    t_idx = roles["title_idx"]
    if t_idx is None:
        checks.append(
            CheckItem(
                item="主标题格式",
                standard=f"居中，{t_cfg['size_pt']}pt {t_cfg['font_name']}",
                actual="未检测到主标题段落",
                status="FAIL",
                suggestion="请在文档开头补充居中排版的公文主标题",
            )
        )
    else:
        tm = para_meta[t_idx]
        t_issues = []
        if tm["alignment"] != WD_ALIGN_PARAGRAPH.CENTER:
            t_issues.append("未居中对齐")
        if tm["size_pt"] is None or not (t_cfg["size_min_pt"] <= tm["size_pt"] <= t_cfg["size_max_pt"]):
            t_issues.append(f"字号{tm['size_pt']}pt不在要求区间({t_cfg['size_min_pt']}–{t_cfg['size_max_pt']}pt)")
        if not font_matches_families(tm["font"], t_cfg["allowed_families"]):
            t_issues.append(f"字体「{tm['font'] or '未指定'}」不符合要求")
        align_str = "居中" if tm["alignment"] == WD_ALIGN_PARAGRAPH.CENTER else "非居中"
        checks.append(
            CheckItem(
                item="主标题格式",
                standard=f"居中，{t_cfg['size_min_pt']:.0f}–{t_cfg['size_max_pt']:.0f}pt（推荐{t_cfg['size_pt']:.0f}pt {t_cfg['font_name']}）",
                actual=f"{align_str}，{tm['size_pt']}pt，字体「{tm['font'] or '默认'}」",
                status="PASS" if not t_issues else "FAIL",
                suggestion="无需修改" if not t_issues else "主标题需修正：" + "；".join(t_issues),
            )
        )

    # 4. Body font & size
    b_cfg = cfg["body"]
    body_indices = roles["body_indices"]
    if not body_indices:
        checks.append(
            CheckItem(
                item="正文字体与字号",
                standard=f"{b_cfg['size_pt']:.0f}pt {b_cfg['font_name']}",
                actual="未检测到正文段落",
                status="WARN",
                suggestion="请确认文档包含正文内容",
            )
        )
    else:
        bad_font_cnt = 0
        bad_size_cnt = 0
        sample_fonts = set()
        sample_sizes = set()
        for idx in body_indices:
            bm = para_meta[idx]
            sample_fonts.add(bm["font"] or "默认")
            if bm["size_pt"] is not None:
                sample_sizes.add(f"{bm['size_pt']}pt")
            if not font_matches_families(bm["font"], b_cfg["allowed_families"]):
                bad_font_cnt += 1
            if bm["size_pt"] is None or not (b_cfg["size_min_pt"] <= bm["size_pt"] <= b_cfg["size_max_pt"]):
                bad_size_cnt += 1
        body_issues = []
        if bad_font_cnt:
            body_issues.append(f"{bad_font_cnt}/{len(body_indices)} 段正文字体不合规")
        if bad_size_cnt:
            body_issues.append(f"{bad_size_cnt}/{len(body_indices)} 段正文字号不合规")
        checks.append(
            CheckItem(
                item="正文字体与字号",
                standard=f"{b_cfg['size_min_pt']:.0f}–{b_cfg['size_max_pt']:.1f}pt（推荐{b_cfg['size_pt']:.0f}pt {b_cfg['font_name']}/仿宋）",
                actual=f"字体：{', '.join(sorted(sample_fonts))}；字号：{', '.join(sorted(sample_sizes)) or '未指定'}",
                status="PASS" if not body_issues else "FAIL",
                suggestion="无需修改" if not body_issues else "请统一正文样式：" + "；".join(body_issues),
            )
        )

    # 5. Body line spacing & first-line indent
    if body_indices:
        bad_ls_cnt = 0
        bad_indent_cnt = 0
        ls_samples = set()
        indent_samples = set()
        for idx in body_indices:
            bm = para_meta[idx]
            ls_pt = bm["line_spacing_pt"]
            ls_mult = bm["line_spacing_mult"]
            ls_ok = False
            if ls_pt is not None:
                ls_samples.add(f"固定{ls_pt}pt")
                if b_cfg["line_spacing_min_pt"] <= ls_pt <= b_cfg["line_spacing_max_pt"]:
                    ls_ok = True
            elif ls_mult is not None:
                ls_samples.add(f"{ls_mult}倍")
                if b_cfg["allow_multiple_line_spacing"] and 1.2 <= ls_mult <= 1.65:
                    ls_ok = True
            else:
                ls_samples.add("默认单倍")
            if not ls_ok:
                bad_ls_cnt += 1

            ind_pt = bm["indent_pt"]
            ind_chars = bm["indent_chars"]
            ind_ok = False
            if ind_chars is not None:
                indent_samples.add(f"{ind_chars:g}字符")
                if 1.8 <= ind_chars <= 2.3:
                    ind_ok = True
            if ind_pt is not None:
                indent_samples.add(f"{ind_pt}pt")
                if b_cfg["first_line_indent_min_pt"] <= ind_pt <= b_cfg["first_line_indent_max_pt"]:
                    ind_ok = True
            if not ind_ok:
                if ind_pt is None and ind_chars is None:
                    indent_samples.add("无缩进")
                bad_indent_cnt += 1

        spacing_issues = []
        if bad_ls_cnt:
            spacing_issues.append(f"{bad_ls_cnt}/{len(body_indices)} 段行距不达标")
        if bad_indent_cnt:
            spacing_issues.append(f"{bad_indent_cnt}/{len(body_indices)} 段首行缩进非 2 字符")
        checks.append(
            CheckItem(
                item="正文行距与首行缩进",
                standard=f"固定行距 {b_cfg['line_spacing_min_pt']}–{b_cfg['line_spacing_max_pt']}pt（推荐{b_cfg['line_spacing_pt']}pt），首行缩进 2 字符",
                actual=f"行距：{', '.join(sorted(ls_samples))}；首行缩进：{', '.join(sorted(indent_samples))}",
                status="PASS" if not spacing_issues else "FAIL",
                suggestion="无需修改" if not spacing_issues else "；".join(spacing_issues) + f"，建议统一设为固定值 {b_cfg['line_spacing_pt']}pt 与首行缩进 2 字符",
            )
        )

    # 6. Heading numbering & level-specific typography
    heading_map: dict[int, HeadingMatch] = roles["heading_map"]
    heading_entries = [(idx, para_texts[idx].strip(), hm) for idx, hm in sorted(heading_map.items())]
    seq_issues = _check_heading_sequence(heading_entries)
    font_issues = []
    h_cfg = cfg["headings"]
    for idx, txt, hm in heading_entries:
        lvl_key = f"l{hm.level}"
        lc = h_cfg[lvl_key]
        pm = para_meta[idx]
        snippet = txt[:20] + ("…" if len(txt) > 20 else "")
        if not font_matches_families(pm["font"], lc["allowed_families"]):
            font_issues.append(
                f"第{idx + 1}段 {hm.level} 级标题「{snippet}」字体为「{pm['font'] or '默认'}」，应为「{lc['font_name']}」"
            )
        if lc.get("bold") and not pm["first_run_bold"]:
            font_issues.append(f"第{idx + 1}段 {hm.level} 级标题「{snippet}」未加粗")

    all_h_issues = seq_issues + font_issues
    if not heading_entries:
        checks.append(
            CheckItem(
                item="标题序号与层级字体",
                standard="四级序号 一、（一）1.（1），对应黑体/楷体/仿宋加粗/仿宋",
                actual="文档未包含分节标题（单段落公文）",
                status="INFO",
                suggestion="单段式简短公文无需分节标题",
            )
        )
    else:
        checks.append(
            CheckItem(
                item="标题序号与层级字体",
                standard="严格按 一、（一）1.（1） 递进，一级黑体/二级楷体/三级仿宋加粗/四级仿宋",
                actual=f"共检测到 {len(heading_entries)} 处层级标题，发现 {len(all_h_issues)} 处问题",
                status="PASS" if not all_h_issues else "FAIL",
                suggestion="无需修改" if not all_h_issues else "；".join(all_h_issues[:6]),
            )
        )

    # 7. Sign-off & date
    date_idx = roles["date_idx"]
    sign_off_idx = roles["sign_off_idx"]
    sd_issues = []
    actual_sd_parts = []
    if sign_off_idx is None:
        sd_issues.append("未检测到独立落款单位段落")
    else:
        sm = para_meta[sign_off_idx]
        actual_sd_parts.append(f"落款「{para_texts[sign_off_idx].strip()}」")
        if cfg["sign_off"]["require_right_aligned"] and sm["alignment"] != WD_ALIGN_PARAGRAPH.RIGHT and sm["left_indent_pt"] < 120:
            sd_issues.append("落款单位未靠右对齐")
    if date_idx is None:
        sd_issues.append("未检测到成文日期段落")
    else:
        d_txt = para_texts[date_idx].strip()
        dm = para_meta[date_idx]
        actual_sd_parts.append(f"日期「{d_txt}」")
        _, d_ok, d_issue = is_any_date(d_txt)
        if not d_ok and d_issue:
            sd_issues.append(d_issue)
        if cfg["sign_off"]["require_right_aligned"] and dm["alignment"] != WD_ALIGN_PARAGRAPH.RIGHT and dm["left_indent_pt"] < 120:
            sd_issues.append("成文日期未靠右对齐")
        if sign_off_idx is not None and date_idx <= sign_off_idx:
            sd_issues.append("成文日期应位于落款单位下方")

    checks.append(
        CheckItem(
            item="落款与成文日期",
            standard="落款单位与成文日期靠右对齐，日期格式 YYYY年M月D日（不补零）",
            actual="；".join(actual_sd_parts) if actual_sd_parts else "缺失落款与日期",
            status="PASS" if not sd_issues else "FAIL",
            suggestion="无需修改" if not sd_issues else "；".join(sd_issues),
        )
    )

    # 8. Footer page number
    has_pn = _check_footer_has_page_number(doc, qn)
    pn_req = cfg["page_number"]["required"]
    checks.append(
        CheckItem(
            item="页脚页码规范",
            standard="页脚居中设置页码（如 — 1 —）",
            actual="已设置页脚页码" if has_pn else "未检测到页脚页码",
            status="PASS" if has_pn else ("WARN" if pn_req else "INFO"),
            suggestion="无需修改" if has_pn else "建议在页脚居中插入 `— PAGE —` 格式页码",
        )
    )

    return {
        "file": str(path),
        "file_type": "docx",
        "preset": cfg["label"],
        "summary": _status_summary(checks),
        "checks": [c.__dict__ for c in checks],
    }


def check_pdf(path: Path, cfg: dict[str, Any]) -> dict[str, Any]:
    pymupdf = _import_pymupdf()
    pypdf = _import_pypdf()
    if pymupdf is None and pypdf is None:
        print(
            "检查 PDF 需要 pypdf 或 PyMuPDF。请运行：pip install -r requirements.txt",
            file=sys.stderr,
        )
        raise SystemExit(2)

    lines: list[str] = []
    page_w_mm, page_h_mm = 0.0, 0.0
    if pymupdf is not None:
        with pymupdf.open(str(path)) as doc:
            if len(doc) > 0:
                rect = doc[0].rect
                page_w_mm = round(rect.width * 25.4 / 72.0, 1)
                page_h_mm = round(rect.height * 25.4 / 72.0, 1)
            for page in doc:
                lines.extend(page.get_text("text").splitlines())
    else:
        reader = pypdf.PdfReader(str(path))
        if reader.pages:
            box = reader.pages[0].mediabox
            page_w_mm = round(float(box.width) * 25.4 / 72.0, 1)
            page_h_mm = round(float(box.height) * 25.4 / 72.0, 1)
        for page in reader.pages:
            lines.extend((page.extract_text() or "").splitlines())

    checks: list[CheckItem] = []
    p_cfg = cfg["page_mm"]
    size_ok = abs(page_w_mm - p_cfg["width"]) <= p_cfg["tolerance"] and abs(page_h_mm - p_cfg["height"]) <= p_cfg["tolerance"]
    checks.append(
        CheckItem(
            item="纸张尺寸",
            standard=f"A4（{p_cfg['width']:.0f}mm × {p_cfg['height']:.0f}mm）",
            actual=f"{page_w_mm:.1f}mm × {page_h_mm:.1f}mm",
            status="PASS" if size_ok else "FAIL",
            suggestion="无需修改" if size_ok else "请将导出页面设为标准 A4 尺寸",
        )
    )

    cleaned = []
    for ln in lines:
        s = ln.strip()
        if not s or re.match(r"^[—\-–]\s*\d+\s*[—\-–]$", s) or re.match(r"^\d{1,3}$", s):
            continue
        # Collapse PDF font-switch spaces inside Chinese dates (e.g. "2026 年 12 月 2 日")
        s = re.sub(r"(\d)\s+([年月日])", r"\1\2", s)
        s = re.sub(r"([年月日])\s+(\d)", r"\1\2", s)
        cleaned.append(s)
    roles = _identify_roles(cleaned, [None] * len(cleaned))
    heading_entries = [(idx, cleaned[idx], hm) for idx, hm in sorted(roles["heading_map"].items())]
    seq_issues = _check_heading_sequence(heading_entries)
    checks.append(
        CheckItem(
            item="标题序号层级（文本层）",
            standard="严格按 一、（一）1.（1） 递进且标点规范",
            actual=f"检测到 {len(heading_entries)} 处标题，发现 {len(seq_issues)} 处序号问题",
            status="PASS" if not seq_issues else "FAIL",
            suggestion="无需修改" if not seq_issues else "；".join(seq_issues[:5]),
        )
    )

    date_idx = roles["date_idx"]
    if date_idx is None:
        checks.append(
            CheckItem(
                item="落款与成文日期（文本层）",
                standard="日期格式 YYYY年M月D日（不补零）",
                actual="未检测到成文日期",
                status="FAIL",
                suggestion="请在文末补充规范落款单位与成文日期",
            )
        )
    else:
        d_txt = cleaned[date_idx]
        _, d_ok, d_issue = is_any_date(d_txt)
        checks.append(
            CheckItem(
                item="落款与成文日期（文本层）",
                standard="日期格式 YYYY年M月D日（不补零）",
                actual=f"检测到日期「{d_txt}」",
                status="PASS" if d_ok else "FAIL",
                suggestion="无需修改" if d_ok else (d_issue or "请改为 YYYY年M月D日"),
            )
        )

    checks.append(
        CheckItem(
            item="DOCX XML 样式项（页边距/字体/行距/缩进）",
            standard="需基于源 .docx 检查精确样式属性",
            actual="PDF 输入仅执行纸张尺寸与文本层级校验",
            status="INFO",
            suggestion="如需核验精确页边距、字体与固定行距，请传入原始 .docx 文件",
        )
    )

    return {
        "file": str(path),
        "file_type": "pdf",
        "preset": cfg["label"],
        "summary": _status_summary(checks),
        "checks": [c.__dict__ for c in checks],
    }


def render_report_markdown(result: dict[str, Any]) -> str:
    s = result["summary"]
    verdict = "全部合规通过" if s["passed"] else f"存在 {s['fail']} 项不合规，需修改"
    lines = [
        "# 中文公文格式合规检查表",
        "",
        f"- **检查文件**：`{result['file']}`",
        f"- **采用规范**：{result['preset']}",
        f"- **总体结论**：**{verdict}**（通过 {s['pass']} / 警告 {s['warn']} / 失败 {s['fail']} / 提示 {s['info']}）",
        "",
        "| 检查项 | 标准要求 | 实测结果 | 状态 | 修复建议 |",
        "| --- | --- | --- | --- | --- |",
    ]
    for c in result["checks"]:
        lines.append(
            f"| {c['item']} | {c['standard']} | {c['actual']} | **{c['status']}** | {c['suggestion']} |"
        )
    return "\n".join(lines) + "\n"


# ---------------------------------------------------------------------------
# Structured Input Parsing (Markdown & JSON) for `generate`
# ---------------------------------------------------------------------------


def _parse_simple_frontmatter(raw: str) -> tuple[dict[str, str], str]:
    if not raw.startswith("---"):
        return {}, raw
    parts = raw.split("---", 2)
    if len(parts) < 3:
        return {}, raw
    meta: dict[str, str] = {}
    for line in parts[1].splitlines():
        line = line.strip()
        if not line or line.startswith("#") or ":" not in line:
            continue
        k, v = line.split(":", 1)
        meta[k.strip()] = v.strip().strip('"').strip("'")
    return meta, parts[2].lstrip("\r\n")


def parse_input_document(path: Path) -> dict[str, Any]:
    raw = path.read_text(encoding="utf-8")
    if path.suffix.lower() == ".json":
        data = json.loads(raw)
        if "blocks" not in data and "paragraphs" in data:
            data["blocks"] = [
                {"type": "paragraph", "text": t} for t in data["paragraphs"]
            ]
        return data

    meta, body = _parse_simple_frontmatter(raw)
    title = meta.get("title", "")
    blocks: list[dict[str, Any]] = []

    # Auto-numbering counters when user writes Markdown ## / ### / #### without explicit Chinese numerals
    md_counters = {1: 0, 2: 0, 3: 0, 4: 0}

    for raw_line in body.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if line.startswith("# ") and not title:
            title = line[2:].strip()
            continue

        md_h = re.match(r"^(#{2,5})\s+(.+)$", line)
        if md_h:
            lvl = len(md_h.group(1)) - 1  # ## -> 1, ### -> 2, #### -> 3, ##### -> 4
            txt = md_h.group(2).strip()
            existing = classify_heading(txt)
            if existing is not None:
                fixed, _ = normalize_heading_text(txt)
                blocks.append({"type": f"h{existing.level}", "text": fixed})
            else:
                for deeper in range(lvl + 1, 5):
                    md_counters[deeper] = 0
                md_counters[lvl] += 1
                n = md_counters[lvl]
                if lvl == 1:
                    prefix = f"{int_to_cn(n)}、"
                elif lvl == 2:
                    prefix = f"（{int_to_cn(n)}）"
                elif lvl == 3:
                    prefix = f"{n}."
                else:
                    prefix = f"（{n}）"
                blocks.append({"type": f"h{lvl}", "text": f"{prefix}{txt}"})
            continue

        fixed_txt, h_lvl = normalize_heading_text(line)
        if h_lvl is not None:
            blocks.append({"type": f"h{h_lvl}", "text": fixed_txt})
        else:
            blocks.append({"type": "paragraph", "text": line})

    return {
        "issuer": meta.get("issuer", ""),
        "doc_number": meta.get("doc_number", ""),
        "title": title,
        "recipient": meta.get("recipient", ""),
        "blocks": blocks,
        "attachment": meta.get("attachment", ""),
        "sign_off": meta.get("sign_off", ""),
        "date": normalize_date_str(meta.get("date", "")) if meta.get("date") else "",
        "cc": meta.get("cc", ""),
    }


# ---------------------------------------------------------------------------
# Compliant DOCX Writer
# ---------------------------------------------------------------------------


def _apply_run_font(run, east_asia: str, western: str, size_pt: float, bold: bool, qn, Pt, RGBColor=None, color=None):
    run.font.name = east_asia
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color is not None and RGBColor is not None:
        run.font.color.rgb = RGBColor(*color)
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        from docx.oxml import OxmlElement

        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:eastAsia"), east_asia)
    rfonts.set(qn("w:ascii"), western)
    rfonts.set(qn("w:hAnsi"), western)
    rfonts.set(qn("w:cs"), western)


def _set_paragraph_indent_and_spacing(
    para,
    line_spacing_pt: float,
    first_line_indent_pt: float | None,
    first_line_chars: int | None,
    space_before_pt: float,
    space_after_pt: float,
    alignment,
    qn,
    Pt,
    WD_LINE_SPACING,
):
    pf = para.paragraph_format
    pf.alignment = alignment
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(line_spacing_pt)
    pf.space_before = Pt(space_before_pt)
    pf.space_after = Pt(space_after_pt)
    if first_line_indent_pt is not None:
        pf.first_line_indent = Pt(first_line_indent_pt)
        if first_line_chars is not None:
            ppr = para._p.get_or_add_pPr()
            ind = ppr.find(qn("w:ind"))
            if ind is None:
                from docx.oxml import OxmlElement

                ind = OxmlElement("w:ind")
                ppr.append(ind)
            ind.set(qn("w:firstLineChars"), str(first_line_chars))
    else:
        pf.first_line_indent = Pt(0)


def _add_footer_page_number(section, font_name: str, size_pt: float, wx: dict[str, Any]):
    qn = wx["qn"]
    Pt = wx["Pt"]
    OxmlElement = wx["OxmlElement"]
    WD_ALIGN_PARAGRAPH = wx["WD_ALIGN_PARAGRAPH"]

    footer = section.footer
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def _make_run(txt: str):
        r = p.add_run(txt)
        _apply_run_font(r, font_name, "Times New Roman", size_pt, False, qn, Pt)
        return r

    _make_run("— ")

    r_begin = p.add_run()
    _apply_run_font(r_begin, font_name, "Times New Roman", size_pt, False, qn, Pt)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r_begin._r.append(fld_begin)

    r_instr = p.add_run()
    _apply_run_font(r_instr, font_name, "Times New Roman", size_pt, False, qn, Pt)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    r_instr._r.append(instr)

    r_sep = p.add_run()
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep._r.append(fld_sep)

    _make_run("1")

    r_end = p.add_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end._r.append(fld_end)

    _make_run(" —")


def _add_red_divider(para, qn, OxmlElement):
    ppr = para._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "18")
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), "C2352B")
    pbdr.append(bottom)
    ppr.append(pbdr)


def write_compliant_docx(doc_data: dict[str, Any], out_path: Path, cfg: dict[str, Any]) -> None:
    wx = _require_docx()
    Document = wx["Document"]
    WD_ALIGN_PARAGRAPH = wx["WD_ALIGN_PARAGRAPH"]
    WD_LINE_SPACING = wx["WD_LINE_SPACING"]
    OxmlElement = wx["OxmlElement"]
    qn = wx["qn"]
    Mm = wx["Mm"]
    Pt = wx["Pt"]
    RGBColor = wx["RGBColor"]

    doc = Document()

    # Configure Normal style cleanly
    b_cfg = cfg["body"]
    normal_style = doc.styles["Normal"]
    normal_style.font.name = b_cfg["font_name"]
    normal_style.font.size = Pt(b_cfg["size_pt"])
    n_rpr = normal_style.element.get_or_add_rPr()
    n_rfonts = n_rpr.find(qn("w:rFonts"))
    if n_rfonts is None:
        n_rfonts = OxmlElement("w:rFonts")
        n_rpr.insert(0, n_rfonts)
    n_rfonts.set(qn("w:eastAsia"), b_cfg["font_name"])
    n_rfonts.set(qn("w:ascii"), b_cfg["western_font"])
    n_rfonts.set(qn("w:hAnsi"), b_cfg["western_font"])

    # Page setup
    sec = doc.sections[0]
    sec.page_width = Mm(cfg["page_mm"]["width"])
    sec.page_height = Mm(cfg["page_mm"]["height"])
    sec.top_margin = Mm(cfg["margins_mm"]["top"])
    sec.bottom_margin = Mm(cfg["margins_mm"]["bottom"])
    sec.left_margin = Mm(cfg["margins_mm"]["left"])
    sec.right_margin = Mm(cfg["margins_mm"]["right"])

    western = b_cfg["western_font"]
    body_size = b_cfg["size_pt"]
    body_ls = b_cfg["line_spacing_pt"]
    indent_pt = round(body_size * b_cfg["first_line_indent_chars"], 2)
    indent_chars = int(round(b_cfg["first_line_indent_chars"] * 100))

    # Optional red letterhead (issuer + doc_number)
    issuer = (doc_data.get("issuer") or "").strip()
    doc_number = (doc_data.get("doc_number") or "").strip()
    if issuer:
        p_iss = doc.add_paragraph()
        _set_paragraph_indent_and_spacing(
            p_iss, 36.0, None, None, 0, 6, WD_ALIGN_PARAGRAPH.CENTER, qn, Pt, WD_LINE_SPACING
        )
        r_iss = p_iss.add_run(issuer if issuer.endswith("文件") else f"{issuer}文件")
        _apply_run_font(r_iss, "方正小标宋简体", western, 26.0, True, qn, Pt, RGBColor, (194, 53, 43))
    if doc_number:
        p_num = doc.add_paragraph()
        _set_paragraph_indent_and_spacing(
            p_num, body_ls, None, None, 0, 12, WD_ALIGN_PARAGRAPH.CENTER, qn, Pt, WD_LINE_SPACING
        )
        r_num = p_num.add_run(doc_number)
        _apply_run_font(r_num, b_cfg["font_name"], western, body_size, False, qn, Pt)
        _add_red_divider(p_num, qn, OxmlElement)
    elif issuer:
        _add_red_divider(p_iss, qn, OxmlElement)

    # Main Title
    t_cfg = cfg["title"]
    title_text = (doc_data.get("title") or "公文标题").strip()
    p_title = doc.add_paragraph()
    _set_paragraph_indent_and_spacing(
        p_title,
        t_cfg["line_spacing_pt"],
        None,
        None,
        12 if (issuer or doc_number) else 0,
        14,
        WD_ALIGN_PARAGRAPH.CENTER,
        qn,
        Pt,
        WD_LINE_SPACING,
    )
    r_title = p_title.add_run(title_text)
    _apply_run_font(
        r_title,
        t_cfg["font_name"],
        western,
        t_cfg["size_pt"],
        bool(t_cfg.get("bold", False)),
        qn,
        Pt,
    )

    # Recipient / Salutation
    recipient = (doc_data.get("recipient") or "").strip()
    if recipient:
        if not recipient.endswith(("：", ":")):
            recipient += "："
        elif recipient.endswith(":"):
            recipient = recipient[:-1] + "："
        p_rec = doc.add_paragraph()
        _set_paragraph_indent_and_spacing(
            p_rec, body_ls, None, None, 0, 0, WD_ALIGN_PARAGRAPH.LEFT, qn, Pt, WD_LINE_SPACING
        )
        r_rec = p_rec.add_run(recipient)
        _apply_run_font(r_rec, b_cfg["font_name"], western, body_size, False, qn, Pt)

    # Body & Headings
    h_cfg = cfg["headings"]
    for blk in doc_data.get("blocks", []):
        btype = blk.get("type", "paragraph")
        txt = (blk.get("text") or "").strip()
        if not txt:
            continue
        p = doc.add_paragraph()
        _set_paragraph_indent_and_spacing(
            p,
            body_ls,
            indent_pt,
            indent_chars,
            0,
            0,
            WD_ALIGN_PARAGRAPH.JUSTIFY,
            qn,
            Pt,
            WD_LINE_SPACING,
        )
        if btype in ("h1", "h2", "h3", "h4"):
            lc = h_cfg["l" + btype[1]]
            r = p.add_run(txt)
            _apply_run_font(r, lc["font_name"], western, lc["size_pt"], bool(lc.get("bold", False)), qn, Pt)
        else:
            r = p.add_run(txt)
            _apply_run_font(r, b_cfg["font_name"], western, body_size, False, qn, Pt)

    # Optional attachment
    attachment = (doc_data.get("attachment") or "").strip()
    if attachment:
        p_att = doc.add_paragraph()
        _set_paragraph_indent_and_spacing(
            p_att, body_ls, indent_pt, indent_chars, 14, 0, WD_ALIGN_PARAGRAPH.LEFT, qn, Pt, WD_LINE_SPACING
        )
        att_txt = attachment if attachment.startswith("附件") else f"附件：{attachment}"
        r_att = p_att.add_run(att_txt)
        _apply_run_font(r_att, b_cfg["font_name"], western, body_size, False, qn, Pt)

    # Sign-off & Date
    sign_off = (doc_data.get("sign_off") or "").strip()
    date_str = normalize_date_str(doc_data.get("date") or "")
    if sign_off:
        p_so = doc.add_paragraph()
        _set_paragraph_indent_and_spacing(
            p_so, body_ls, None, None, 28, 0, WD_ALIGN_PARAGRAPH.RIGHT, qn, Pt, WD_LINE_SPACING
        )
        r_so = p_so.add_run(sign_off)
        _apply_run_font(r_so, b_cfg["font_name"], western, body_size, False, qn, Pt)
    if date_str:
        p_dt = doc.add_paragraph()
        _set_paragraph_indent_and_spacing(
            p_dt,
            body_ls,
            None,
            None,
            0 if sign_off else 28,
            0,
            WD_ALIGN_PARAGRAPH.RIGHT,
            qn,
            Pt,
            WD_LINE_SPACING,
        )
        r_dt = p_dt.add_run(date_str)
        _apply_run_font(r_dt, b_cfg["font_name"], western, body_size, False, qn, Pt)

    # Optional CC
    cc = (doc_data.get("cc") or "").strip()
    if cc:
        p_cc = doc.add_paragraph()
        _set_paragraph_indent_and_spacing(
            p_cc, 24.0, None, None, 20, 0, WD_ALIGN_PARAGRAPH.LEFT, qn, Pt, WD_LINE_SPACING
        )
        cc_txt = cc if cc.startswith("抄送") else f"抄送：{cc}"
        r_cc = p_cc.add_run(cc_txt)
        _apply_run_font(r_cc, b_cfg["font_name"], western, 14.0, False, qn, Pt)

    # Footer page number
    pn_cfg = cfg["page_number"]
    _add_footer_page_number(sec, pn_cfg["font_name"], pn_cfg["size_pt"], wx)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


# ---------------------------------------------------------------------------
# Auto-Fix Existing Non-Compliant DOCX
# ---------------------------------------------------------------------------


def extract_doc_data_from_docx(path: Path) -> dict[str, Any]:
    wx = _require_docx()
    Document = wx["Document"]
    doc = Document(str(path))

    raw_texts = [p.text.strip() for p in doc.paragraphs]
    roles = _identify_roles(raw_texts, [None] * len(raw_texts))

    issuer = ""
    doc_number = ""
    title_idx = roles["title_idx"]
    if title_idx is not None:
        for i in range(title_idx):
            t = raw_texts[i]
            if not t:
                continue
            if RE_DOC_NUMBER.match(t):
                doc_number = t
            elif t.endswith("文件"):
                issuer = t

    title = raw_texts[title_idx] if title_idx is not None else "未命名公文"
    recipient = raw_texts[roles["recipient_idx"]] if roles["recipient_idx"] is not None else ""
    sign_off = raw_texts[roles["sign_off_idx"]] if roles["sign_off_idx"] is not None else ""
    date_str = normalize_date_str(raw_texts[roles["date_idx"]]) if roles["date_idx"] is not None else ""

    special = {i for i in (title_idx, roles["recipient_idx"], roles["sign_off_idx"], roles["date_idx"]) if i is not None}
    if title_idx is not None:
        for i in range(title_idx):
            special.add(i)

    attachment = ""
    cc = ""
    blocks: list[dict[str, Any]] = []
    for i, t in enumerate(raw_texts):
        if not t or i in special:
            continue
        if t.startswith(("附件：", "附件:")):
            attachment = t
            continue
        if t.startswith(("抄送：", "抄送:")):
            cc = t
            continue
        fixed, h_lvl = normalize_heading_text(t)
        if h_lvl is not None:
            blocks.append({"type": f"h{h_lvl}", "text": fixed})
        else:
            blocks.append({"type": "paragraph", "text": t})

    return {
        "issuer": issuer,
        "doc_number": doc_number,
        "title": title,
        "recipient": recipient,
        "blocks": blocks,
        "attachment": attachment,
        "sign_off": sign_off,
        "date": date_str,
        "cc": cc,
    }


# ---------------------------------------------------------------------------
# Multi-Engine PDF Export (LibreOffice -> Windows Word COM -> PyMuPDF)
# ---------------------------------------------------------------------------


def _find_libreoffice() -> str | None:
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    for candidate in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if Path(candidate).exists():
            return candidate
    return None


def _export_pdf_libreoffice(docx_path: Path, pdf_path: Path) -> bool:
    soffice = _find_libreoffice()
    if not soffice:
        return False
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="cn_doc_lo_") as tmpdir:
        cmd = [
            soffice,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            tmpdir,
            str(docx_path.resolve()),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=90)
        generated = Path(tmpdir) / f"{docx_path.stem}.pdf"
        if res.returncode == 0 and generated.exists():
            shutil.move(str(generated), str(pdf_path))
            return True
    return False


def _has_windows_word() -> bool:
    if sys.platform != "win32":
        return False
    for p in (
        r"C:\Program Files\Microsoft Office\Root\Office16\WINWORD.EXE",
        r"C:\Program Files (x86)\Microsoft Office\Root\Office16\WINWORD.EXE",
        r"C:\Program Files\Microsoft Office\Office16\WINWORD.EXE",
    ):
        if Path(p).exists():
            return True
    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE,
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE",
        ):
            return True
    except Exception:
        return False


def _export_pdf_word_com(docx_path: Path, pdf_path: Path) -> bool:
    if not _has_windows_word():
        return False
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    ps_script = """
$ErrorActionPreference = 'Stop'
$inPath = $env:CN_DOC_IN
$outPath = $env:CN_DOC_OUT
$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($inPath, $false, $true)
    $doc.ExportAsFixedFormat($outPath, 17)
} finally {
    if ($doc -ne $null) {
        try { $doc.Close($false) } catch {}
        [void][System.Runtime.Interopservices.Marshal]::ReleaseComObject($doc)
    }
    if ($word -ne $null) {
        try { $word.Quit($false) } catch {}
        [void][System.Runtime.Interopservices.Marshal]::ReleaseComObject($word)
    }
}
"""
    env = os.environ.copy()
    env["CN_DOC_IN"] = str(docx_path.resolve())
    env["CN_DOC_OUT"] = str(pdf_path.resolve())
    with tempfile.NamedTemporaryFile(
        mode="w", suffix=".ps1", encoding="utf-8-sig", delete=False
    ) as tf:
        tf.write(ps_script)
        ps_file = Path(tf.name)
    try:
        res = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps_file)],
            env=env,
            capture_output=True,
            text=True,
            timeout=90,
        )
        return res.returncode == 0 and pdf_path.exists() and pdf_path.stat().st_size > 0
    except Exception:
        return False
    finally:
        try:
            ps_file.unlink(missing_ok=True)
        except Exception:
            pass


def _find_cjk_font_files() -> dict[str, str | None]:
    search_dirs = [
        Path(r"C:\Windows\Fonts"),
        Path("/usr/share/fonts"),
        Path("/System/Library/Fonts"),
        Path("/Library/Fonts"),
    ]
    candidates = {
        "fangsong": ["simfang.ttf", "STFANGSO.TTF", "NotoSerifCJK-Regular.ttc"],
        "heiti": ["simhei.ttf", "msyh.ttc", "NotoSansCJK-Bold.ttc"],
        "kaiti": ["simkai.ttf", "STKAITI.TTF", "simfang.ttf"],
        "songti": ["simsun.ttc", "STSONG.TTF", "NotoSerifCJK-Regular.ttc"],
    }
    found: dict[str, str | None] = {}
    for role, names in candidates.items():
        hit = None
        for d in search_dirs:
            if not d.exists():
                continue
            for n in names:
                p = d / n
                if p.exists():
                    hit = str(p)
                    break
            if hit:
                break
        found[role] = hit
    return found


def _export_pdf_pymupdf(doc_data: dict[str, Any], pdf_path: Path, cfg: dict[str, Any]) -> bool:
    pymupdf = _import_pymupdf()
    if pymupdf is None:
        return False

    fonts = _find_cjk_font_files()
    mm_to_pt = 72.0 / 25.4
    page_w = cfg["page_mm"]["width"] * mm_to_pt
    page_h = cfg["page_mm"]["height"] * mm_to_pt
    m_top = cfg["margins_mm"]["top"] * mm_to_pt
    m_bot = cfg["margins_mm"]["bottom"] * mm_to_pt
    m_left = cfg["margins_mm"]["left"] * mm_to_pt
    m_right = cfg["margins_mm"]["right"] * mm_to_pt
    usable_w = page_w - m_left - m_right

    pdf_doc = pymupdf.open()

    def _new_page():
        page = pdf_doc.new_page(width=page_w, height=page_h)
        # Register available fonts per page
        for role, fpath in fonts.items():
            if fpath:
                page.insert_font(fontname=f"cn_{role}", fontfile=fpath)
        return page

    def _font_obj(role: str):
        fpath = fonts.get(role)
        if fpath:
            return pymupdf.Font(fontfile=fpath), f"cn_{role}"
        return pymupdf.Font("china-s"), "china-s"

    page = _new_page()
    y = m_top

    def _wrap_text(text: str, font_obj, fontsize: float, first_w: float, next_w: float) -> list[str]:
        lines: list[str] = []
        cur = ""
        limit = first_w
        for ch in text:
            if font_obj.text_length(cur + ch, fontsize=fontsize) > limit and cur:
                lines.append(cur)
                cur = ch
                limit = next_w
            else:
                cur += ch
        if cur:
            lines.append(cur)
        return lines or [""]

    def _draw_paragraph(
        text: str,
        role: str,
        fontsize: float,
        line_h: float,
        align: str = "left",
        indent_pt: float = 0.0,
        space_before: float = 0.0,
        space_after: float = 0.0,
        color: tuple[float, float, float] = (0, 0, 0),
        bottom_red_line: bool = False,
    ):
        nonlocal page, y
        font_obj, fname = _font_obj(role)
        y += space_before
        wrapped = _wrap_text(text, font_obj, fontsize, usable_w - indent_pt, usable_w)
        for idx, ln in enumerate(wrapped):
            if y + line_h > page_h - m_bot:
                page = _new_page()
                y = m_top
            tw = font_obj.text_length(ln, fontsize=fontsize)
            if align == "center":
                x = m_left + max(0.0, (usable_w - tw) / 2.0)
            elif align == "right":
                x = m_left + max(0.0, usable_w - tw)
            else:
                x = m_left + (indent_pt if idx == 0 else 0.0)
            page.insert_text((x, y + fontsize), ln, fontname=fname, fontsize=fontsize, color=color)
            y += line_h
        if bottom_red_line:
            page.draw_line(
                pymupdf.Point(m_left, y + 4),
                pymupdf.Point(page_w - m_right, y + 4),
                color=(0.76, 0.21, 0.17),
                width=2.0,
            )
            y += 10
        y += space_after

    b_cfg = cfg["body"]
    t_cfg = cfg["title"]
    body_size = b_cfg["size_pt"]
    body_lh = b_cfg["line_spacing_pt"]
    indent_pt = body_size * b_cfg["first_line_indent_chars"]

    issuer = (doc_data.get("issuer") or "").strip()
    doc_number = (doc_data.get("doc_number") or "").strip()
    if issuer:
        _draw_paragraph(
            issuer if issuer.endswith("文件") else f"{issuer}文件",
            "songti",
            24.0,
            34.0,
            align="center",
            space_after=4,
            color=(0.76, 0.21, 0.17),
            bottom_red_line=not bool(doc_number),
        )
    if doc_number:
        _draw_paragraph(
            doc_number,
            "fangsong",
            body_size,
            body_lh,
            align="center",
            space_after=10,
            bottom_red_line=True,
        )

    _draw_paragraph(
        (doc_data.get("title") or "公文标题").strip(),
        "songti" if "songti" in t_cfg["allowed_families"] else "heiti",
        t_cfg["size_pt"],
        t_cfg["line_spacing_pt"],
        align="center",
        space_before=8 if (issuer or doc_number) else 0,
        space_after=12,
    )

    recipient = (doc_data.get("recipient") or "").strip()
    if recipient:
        if not recipient.endswith("："):
            recipient = recipient.rstrip(":") + "："
        _draw_paragraph(recipient, "fangsong", body_size, body_lh, align="left")

    for blk in doc_data.get("blocks", []):
        btype = blk.get("type", "paragraph")
        txt = (blk.get("text") or "").strip()
        if not txt:
            continue
        role = {"h1": "heiti", "h2": "kaiti", "h3": "fangsong", "h4": "fangsong"}.get(btype, "fangsong")
        _draw_paragraph(txt, role, body_size, body_lh, align="left", indent_pt=indent_pt)

    attachment = (doc_data.get("attachment") or "").strip()
    if attachment:
        att_txt = attachment if attachment.startswith("附件") else f"附件：{attachment}"
        _draw_paragraph(att_txt, "fangsong", body_size, body_lh, align="left", indent_pt=indent_pt, space_before=12)

    sign_off = (doc_data.get("sign_off") or "").strip()
    date_str = normalize_date_str(doc_data.get("date") or "")
    if sign_off:
        _draw_paragraph(sign_off, "fangsong", body_size, body_lh, align="right", space_before=24)
    if date_str:
        _draw_paragraph(date_str, "fangsong", body_size, body_lh, align="right", space_before=0 if sign_off else 24)

    cc = (doc_data.get("cc") or "").strip()
    if cc:
        cc_txt = cc if cc.startswith("抄送") else f"抄送：{cc}"
        _draw_paragraph(cc_txt, "fangsong", 14.0, 24.0, align="left", space_before=16)

    # Footer page numbers on all pages
    fn_obj, fn_name = _font_obj("songti")
    pn_size = cfg["page_number"]["size_pt"]
    for idx, pg in enumerate(pdf_doc, start=1):
        label = f"— {idx} —"
        tw = fn_obj.text_length(label, fontsize=pn_size)
        pg.insert_text(
            ((page_w - tw) / 2.0, page_h - (m_bot / 2.0)),
            label,
            fontname=fn_name,
            fontsize=pn_size,
            color=(0, 0, 0),
        )

    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    pdf_doc.save(str(pdf_path))
    pdf_doc.close()
    return pdf_path.exists() and pdf_path.stat().st_size > 0


def export_pdf(
    docx_path: Path,
    pdf_path: Path,
    doc_data: dict[str, Any],
    cfg: dict[str, Any],
    engine: str = "auto",
) -> tuple[str | None, str | None]:
    """Export PDF using chosen engine or auto fallback chain. Returns (engine_used, notice)."""
    if engine == "none":
        return None, None

    order = (
        ["libreoffice", "word", "pymupdf"]
        if engine == "auto"
        else [engine]
    )
    for eng in order:
        if eng == "libreoffice" and _export_pdf_libreoffice(docx_path, pdf_path):
            return "libreoffice", None
        if eng == "word" and _export_pdf_word_com(docx_path, pdf_path):
            return "word", None
        if eng == "pymupdf" and _export_pdf_pymupdf(doc_data, pdf_path, cfg):
            notice = (
                "提示：未检测到 LibreOffice 或 Microsoft Word，已自动降级为 PyMuPDF 嵌入系统中文字体渲染 PDF。"
                "如需 100% 还原 Word 分页，请在安装 LibreOffice 或 Word 的环境中重新导出。"
                if engine == "auto"
                else None
            )
            return "pymupdf", notice

    return None, f"警告：未能使用引擎「{engine}」导出 PDF，已保留合规 .docx 文件。"


# ---------------------------------------------------------------------------
# CLI Entry Point
# ---------------------------------------------------------------------------


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="check-official-doc.py",
        description="中文公文合规检查、自动排版生成与格式修复工具（GB/T 9704-2012 & 国企规范）",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    # check
    p_chk = sub.add_parser("check", help="检查已有 .docx 或 .pdf 公文格式合规性")
    p_chk.add_argument("input", help="待检查的 .docx 或 .pdf 文件路径")
    p_chk.add_argument("--preset", choices=["gov", "soe"], default="gov", help="规范预设（默认 gov）")
    p_chk.add_argument("--profile", help="自定义 JSON 规范覆盖路径")
    p_chk.add_argument("--format", choices=["markdown", "json"], default="markdown", help="输出格式")
    p_chk.add_argument("--output", help="将检查报告写入指定文件")
    p_chk.add_argument("--no-fail-exit", action="store_true", help="即使存在不合规项也返回退出码 0")

    # generate
    p_gen = sub.add_parser("generate", help="从结构化 Markdown 或 JSON 一键生成合规公文")
    p_gen.add_argument("input", help="输入的 .md 或 .json 文件路径")
    p_gen.add_argument("--output", "-o", required=True, help="输出合规 .docx 文件路径")
    p_gen.add_argument("--pdf", help="可选：同步导出 .pdf 文件路径")
    p_gen.add_argument(
        "--pdf-engine",
        choices=["auto", "libreoffice", "word", "pymupdf", "none"],
        default="auto",
        help="PDF 导出引擎（默认 auto）",
    )
    p_gen.add_argument("--preset", choices=["gov", "soe"], default="gov", help="规范预设（默认 gov）")
    p_gen.add_argument("--profile", help="自定义 JSON 规范覆盖路径")
    p_gen.add_argument("--report", help="可选：将生成后的自检合规表保存到指定路径")
    p_gen.add_argument("--format", choices=["markdown", "json"], default="markdown", help="自检报告格式")

    # fix
    p_fix = sub.add_parser("fix", help="自动修复不合规 .docx 并输出标准公文")
    p_fix.add_argument("input", help="待修复的 .docx 文件路径")
    p_fix.add_argument("--output", "-o", required=True, help="修复后输出的 .docx 文件路径")
    p_fix.add_argument("--pdf", help="可选：同步导出 .pdf 文件路径")
    p_fix.add_argument(
        "--pdf-engine",
        choices=["auto", "libreoffice", "word", "pymupdf", "none"],
        default="auto",
        help="PDF 导出引擎（默认 auto）",
    )
    p_fix.add_argument("--preset", choices=["gov", "soe"], default="gov", help="规范预设（默认 gov）")
    p_fix.add_argument("--profile", help="自定义 JSON 规范覆盖路径")
    p_fix.add_argument("--report", help="可选：将修复后的自检合规表保存到指定路径")
    p_fix.add_argument("--format", choices=["markdown", "json"], default="markdown", help="自检报告格式")

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    cfg = load_profile(args.preset, args.profile)

    if args.command == "check":
        in_path = Path(args.input)
        if not in_path.exists():
            print(f"错误：输入文件不存在：{in_path}", file=sys.stderr)
            return 2
        if in_path.suffix.lower() == ".docx":
            result = check_docx(in_path, cfg)
        elif in_path.suffix.lower() == ".pdf":
            result = check_pdf(in_path, cfg)
        else:
            print(f"错误：不支持的文件格式「{in_path.suffix}」，仅支持 .docx 与 .pdf", file=sys.stderr)
            return 2

        rendered = (
            json.dumps(result, ensure_ascii=False, indent=2)
            if args.format == "json"
            else render_report_markdown(result)
        )
        if args.output:
            out = Path(args.output)
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_text(rendered, encoding="utf-8")
        else:
            print(rendered, end="")
        return 0 if (result["summary"]["passed"] or args.no_fail_exit) else 1

    if args.command in ("generate", "fix"):
        in_path = Path(args.input)
        if not in_path.exists():
            print(f"错误：输入文件不存在：{in_path}", file=sys.stderr)
            return 2
        out_docx = Path(args.output)
        if args.command == "generate":
            doc_data = parse_input_document(in_path)
        else:
            if in_path.suffix.lower() != ".docx":
                print("错误：fix 子命令仅支持 .docx 输入文件", file=sys.stderr)
                return 2
            doc_data = extract_doc_data_from_docx(in_path)

        write_compliant_docx(doc_data, out_docx, cfg)
        result = check_docx(out_docx, cfg)

        pdf_engine_used = None
        pdf_notice = None
        if args.pdf:
            pdf_engine_used, pdf_notice = export_pdf(
                out_docx, Path(args.pdf), doc_data, cfg, engine=args.pdf_engine
            )
            result["pdf_export"] = {
                "path": str(args.pdf),
                "engine": pdf_engine_used,
                "notice": pdf_notice,
            }

        rendered = (
            json.dumps(result, ensure_ascii=False, indent=2)
            if args.format == "json"
            else render_report_markdown(result)
        )
        if pdf_notice and args.format == "markdown":
            rendered += f"\n> {pdf_notice}\n"
        if pdf_engine_used and args.format == "markdown":
            rendered += f"\n- **PDF 导出**：`{args.pdf}`（引擎：`{pdf_engine_used}`）\n"

        if args.report:
            rep = Path(args.report)
            rep.parent.mkdir(parents=True, exist_ok=True)
            rep.write_text(rendered, encoding="utf-8")
        print(rendered, end="")
        return 0 if result["summary"]["passed"] else 1

    return 2


if __name__ == "__main__":
    raise SystemExit(main())
