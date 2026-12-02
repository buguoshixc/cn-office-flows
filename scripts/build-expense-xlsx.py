#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "openpyxl>=3.1.0",
# ]
# ///
"""Build a finance-ready Chinese reimbursement .xlsx workbook with live Excel formulas.

Supports JSON, CSV, and raw Chinese worklog/invoice text inputs, performs exact
Decimal tax splitting and duplicate-invoice detection, and outputs a two-sheet
Excel workbook:
  1. 报销汇总 (category COUNTIF/SUMIF subtotals, SUM grand totals, RMB uppercase, sign-off)
  2. 报销明细 (flat finance-importable columns, row-level tax formulas, bottom SUM totals,
              duplicate-invoice highlighting)
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import re
import sys
from collections import Counter
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def _require_openpyxl():
    try:
        import openpyxl
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter

        return {
            "openpyxl": openpyxl,
            "Alignment": Alignment,
            "Border": Border,
            "Font": Font,
            "PatternFill": PatternFill,
            "Side": Side,
            "get_column_letter": get_column_letter,
        }
    except ImportError as exc:
        print(
            "缺少依赖 openpyxl。请先运行：pip install -r requirements.txt（或 pip install openpyxl）",
            file=sys.stderr,
        )
        raise SystemExit(2) from exc


# ---------------------------------------------------------------------------
# Categories, Decimal math & Chinese RMB Uppercase Conversion
# ---------------------------------------------------------------------------

CANONICAL_CATEGORIES = [
    "差旅交通",
    "住宿费",
    "餐饮招待",
    "办公采购",
    "通讯与软件服务",
    "会议培训",
    "其他",
]

CATEGORY_KEYWORDS: list[tuple[str, re.Pattern[str]]] = [
    ("差旅交通", re.compile(r"高铁|动车|火车|机票|航班|航空|打车|滴滴|出租车|网约车|地铁|客运|过路|停车|加油|车票|交通")),
    ("住宿费", re.compile(r"酒店|住宿|宾馆|全季|亚朵|如家|汉庭|希尔顿|万豪|民宿|房费")),
    ("餐饮招待", re.compile(r"餐饮|餐费|晚餐|午餐|早餐|招待|宴请|茶歇|咖啡|星巴克|瑞幸|聚餐|工作餐|外卖")),
    ("办公采购", re.compile(r"办公|文具|打印|复印|耗材|硒鼓|纸张|键盘|鼠标|数据线|设备|采购|书籍|图书")),
    ("通讯与软件服务", re.compile(r"云服务|服务器|阿里云|腾讯云|API|域名|证书|软件|订阅|SaaS|话费|流量|宽带|通讯")),
    ("会议培训", re.compile(r"会议|峰会|论坛|培训|课程|考试|认证|会务|场地")),
]


def infer_category(text: str, explicit: str | None = None) -> str:
    if explicit and explicit.strip():
        val = explicit.strip()
        if val in CANONICAL_CATEGORIES:
            return val
        # Map common synonyms
        for cat, pat in CATEGORY_KEYWORDS:
            if pat.search(val):
                return cat
        return val
    for cat, pat in CATEGORY_KEYWORDS:
        if pat.search(text):
            return cat
    return "其他"


def to_decimal(value: Any) -> Decimal | None:
    if value is None:
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    s = str(value).strip()
    if not s:
        return None
    s = s.replace(",", "").replace("¥", "").replace("￥", "").replace("元", "").strip()
    if s.endswith("%"):
        try:
            return (Decimal(s[:-1].strip()) / Decimal("100"))
        except InvalidOperation:
            return None
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def q2(d: Decimal) -> Decimal:
    return d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def normalize_tax_rate(val: Any) -> Decimal:
    if val is None or str(val).strip() in ("", "免税", "无", "-"):
        return Decimal("0")
    s = str(val).strip()
    if s.endswith("%"):
        d = to_decimal(s)
        return d if d is not None and d >= 0 else Decimal("0")
    d = to_decimal(s)
    if d is None or d < 0:
        return Decimal("0")
    # If caller passed 6 or 13 instead of 0.06 / 0.13
    if d >= Decimal("1"):
        return (d / Decimal("100")).quantize(Decimal("0.0001"))
    return d


def rmb_to_uppercase(amount: Decimal) -> str:
    """Convert non-negative Decimal amount (up to trillions) to standard Chinese financial uppercase."""
    amt = q2(amount)
    if amt < 0:
        return "负" + rmb_to_uppercase(-amt)
    if amt == Decimal("0.00"):
        return "零元整"

    digits = "零壹贰叁肆伍陆柒捌玖"
    units = ["", "拾", "佰", "仟"]
    big_units = ["", "万", "亿", "兆"]

    cents_total = int((amt * 100).to_integral_value(rounding=ROUND_HALF_UP))
    yuan = cents_total // 100
    jiao = (cents_total % 100) // 10
    fen = cents_total % 10

    def _convert_4(n: int) -> str:
        res = ""
        zero_flag = False
        for i in range(3, -1, -1):
            d = (n // (10**i)) % 10
            if d == 0:
                if res:
                    zero_flag = True
            else:
                if zero_flag:
                    res += "零"
                    zero_flag = False
                res += digits[d] + units[i]
        return res

    int_str = ""
    if yuan > 0:
        groups: list[int] = []
        tmp = yuan
        while tmp > 0:
            groups.append(tmp % 10000)
            tmp //= 10000
        need_zero = False
        for idx in range(len(groups) - 1, -1, -1):
            g = groups[idx]
            if g == 0:
                if int_str:
                    need_zero = True
            else:
                if need_zero or (int_str and g < 1000):
                    int_str += "零"
                    need_zero = False
                int_str += _convert_4(g) + big_units[idx]
        int_str += "元"

    frac_str = ""
    if jiao == 0 and fen == 0:
        frac_str = "整"
    elif jiao > 0 and fen == 0:
        frac_str = f"{digits[jiao]}角整"
    elif jiao == 0 and fen > 0:
        frac_str = (f"零{digits[fen]}分" if yuan > 0 else f"{digits[fen]}分")
    else:
        frac_str = f"{digits[jiao]}角{digits[fen]}分"

    return int_str + frac_str


# ---------------------------------------------------------------------------
# Multi-Format Input Parsers (JSON / CSV / Raw Chinese Invoice & Chat Text)
# ---------------------------------------------------------------------------

FIELD_ALIASES: dict[str, tuple[str, ...]] = {
    "date": ("date", "消费日期", "日期", "开票日期", "发生日期"),
    "category": ("category", "费用类别", "类别", "科目", "费用类型"),
    "description": ("description", "事由说明", "事由", "摘要", "项目名称", "说明", "内容"),
    "invoice_no": ("invoice_no", "发票号码", "发票号", "票号", "单据号"),
    "tax_rate": ("tax_rate", "税率"),
    "amount_excl_tax": ("amount_excl_tax", "不含税金额", "未税金额", "净额"),
    "tax_amount": ("tax_amount", "税额"),
    "amount": ("amount", "含税金额", "价税合计", "金额", "报销金额", "总额"),
    "applicant": ("applicant", "报销人", "经办人", "姓名"),
    "notes": ("notes", "备注", "备注与异常预警", "说明备注"),
}


def _pick_field(record: dict[str, Any], canonical: str) -> Any:
    for alias in FIELD_ALIASES[canonical]:
        if alias in record and record[alias] not in (None, ""):
            return record[alias]
    return None


def _normalize_date_text(s: str, default_year: int) -> str:
    s = s.strip()
    if not s:
        return ""
    m = re.match(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$", s)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = re.match(r"^(\d{1,2})[-/.月](\d{1,2})日?$", s)
    if m:
        return f"{default_year:04d}-{int(m.group(1)):02d}-{int(m.group(2)):02d}"
    return s


def _normalize_item(raw: dict[str, Any], default_applicant: str, default_year: int) -> dict[str, Any]:
    desc = str(_pick_field(raw, "description") or "").strip()
    explicit_cat = _pick_field(raw, "category")
    category = infer_category(desc, str(explicit_cat) if explicit_cat is not None else None)

    date_val = _normalize_date_text(str(_pick_field(raw, "date") or ""), default_year)
    inv_no = str(_pick_field(raw, "invoice_no") or "").strip()
    tax_rate = normalize_tax_rate(_pick_field(raw, "tax_rate"))

    excl = to_decimal(_pick_field(raw, "amount_excl_tax"))
    tax = to_decimal(_pick_field(raw, "tax_amount"))
    total = to_decimal(_pick_field(raw, "amount"))

    notes_parts: list[str] = []
    raw_notes = str(_pick_field(raw, "notes") or "").strip()
    if raw_notes:
        notes_parts.append(raw_notes)

    formula_mode = "from_total"
    if excl is not None and tax is not None:
        excl = q2(excl)
        tax = q2(tax)
        calc_total = q2(excl + tax)
        formula_mode = "from_excl_tax"
        if total is not None and abs(q2(total) - calc_total) > Decimal("0.01"):
            notes_parts.append(f"⚠ 票面含税({q2(total)})与不含税+税额({calc_total})存在差异")
        total = calc_total
        if tax_rate == Decimal("0") and excl > 0 and tax > 0:
            tax_rate = (tax / excl).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    elif total is not None:
        total = q2(total)
        excl = q2(total / (Decimal("1") + tax_rate)) if tax_rate > 0 else total
        tax = q2(total - excl)
        formula_mode = "from_total"
    elif excl is not None:
        excl = q2(excl)
        tax = q2(excl * tax_rate)
        total = q2(excl + tax)
        formula_mode = "from_excl_tax"
    else:
        raise ValueError(f"报销记录缺少有效金额：{desc or raw}")

    applicant = str(_pick_field(raw, "applicant") or default_applicant or "待确认").strip()

    return {
        "date": date_val,
        "category": category,
        "description": desc or f"{category}报销",
        "invoice_no": inv_no,
        "tax_rate": tax_rate,
        "amount_excl_tax": excl,
        "tax_amount": tax,
        "amount": total,
        "formula_mode": formula_mode,
        "applicant": applicant,
        "notes": "；".join(notes_parts),
    }


def parse_json_input(path: Path, default_applicant: str, default_year: int) -> tuple[dict[str, str], list[dict[str, Any]]]:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    meta: dict[str, str] = {}
    if isinstance(data, dict):
        raw_meta = data.get("meta") or {}
        if isinstance(raw_meta, dict):
            meta = {str(k): str(v) for k, v in raw_meta.items() if v is not None}
        raw_items = data.get("items") or data.get("expenses") or []
    elif isinstance(data, list):
        raw_items = data
    else:
        raise ValueError("JSON 输入必须为对象（含 items）或数组")

    eff_applicant = default_applicant or meta.get("applicant", "")
    items = [_normalize_item(it, eff_applicant, default_year) for it in raw_items]
    return meta, items


def parse_csv_input(path: Path, default_applicant: str, default_year: int) -> tuple[dict[str, str], list[dict[str, Any]]]:
    items: list[dict[str, Any]] = []
    with path.open("r", encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        for row in reader:
            if not any((v or "").strip() for v in row.values()):
                continue
            items.append(_normalize_item(row, default_applicant, default_year))
    return {}, items


RE_TXT_DATE = re.compile(r"(?:20\d{2}[-/.年]\d{1,2}[-/.月]\d{1,2}日?|\b\d{1,2}[-/月]\d{1,2}日?)")
RE_TXT_INV = re.compile(r"(?:发票号码|发票号|票号|Invoice\s*No\.?)[：:\s#]*([A-Za-z0-9]{6,24})", re.IGNORECASE)
RE_TXT_RATE = re.compile(r"(?:税率[：:\s]*)?(\d{1,2}(?:\.\d+)?)\s*%|(免税)")
RE_TXT_EXCL = re.compile(r"(?:不含税金额|未税金额|金额（不含税）)[：:\s¥￥]*(\d+(?:,\d{3})*(?:\.\d{1,2})?)")
RE_TXT_TAX = re.compile(r"(?:税额)[：:\s¥￥]*(\d+(?:,\d{3})*(?:\.\d{1,2})?)")
RE_TXT_TOTAL_EXPLICIT = re.compile(
    r"(?:价税合计|含税金额|报销金额|实付总额|实付)[：:\s¥￥]*(\d+(?:,\d{3})*(?:\.\d{1,2})?)\s*元?"
)
RE_TXT_TOTAL = re.compile(
    r"(?:小计|总计|(?<!不含税)(?<!未税)金额|费用|花费|花了)[：:\s¥￥]*(\d+(?:,\d{3})*(?:\.\d{1,2})?)\s*元?|"
    r"[¥￥]\s*(\d+(?:,\d{3})*(?:\.\d{1,2})?)|"
    r"(\d+(?:,\d{3})*(?:\.\d{1,2})?)\s*元"
)
RE_TXT_APPLICANT = re.compile(r"(?:报销人|经办人|申请人)[：:\s]*([\u4e00-\u9fffA-Za-z]{2,12})")
RE_TXT_ITEM_NAME = re.compile(r"(?:项目名称|事由|消费内容|明细)[：:\s]*([^\n，,；;]+)")
RE_EXPENSE_HINT = re.compile(
    r"发票|报销|价税合计|含税|¥|￥|\d+(?:\.\d{1,2})?\s*元|高铁|机票|酒店|住宿|打车|滴滴|餐费|招待|文具|云服务|会务"
)


def _extract_item_from_chunk(chunk: str, default_applicant: str, default_year: int) -> dict[str, Any] | None:
    if not RE_EXPENSE_HINT.search(chunk):
        return None
    m_excl = RE_TXT_EXCL.search(chunk)
    m_tax = RE_TXT_TAX.search(chunk)
    m_tot_exp = RE_TXT_TOTAL_EXPLICIT.search(chunk)
    m_tot = RE_TXT_TOTAL.search(chunk)

    total_str = None
    if m_tot_exp:
        total_str = m_tot_exp.group(1)
    elif m_tot and not (m_excl and m_tax):
        total_str = m_tot.group(1) or m_tot.group(2) or m_tot.group(3)
    if not total_str and not (m_excl and m_tax):
        return None

    m_date = RE_TXT_DATE.search(chunk)
    m_inv = RE_TXT_INV.search(chunk)
    m_rate = RE_TXT_RATE.search(chunk)
    m_app = RE_TXT_APPLICANT.search(chunk)
    m_name = RE_TXT_ITEM_NAME.search(chunk)

    tax_rate = "0%"
    if m_rate:
        tax_rate = "0%" if m_rate.group(2) else f"{m_rate.group(1)}%"

    if m_name:
        desc = m_name.group(1).strip()
    else:
        # Clean metadata tokens to form a concise description
        desc = chunk
        desc = re.sub(r"^[\-\*•\d\.\)\s]+", "", desc)
        if m_date:
            desc = desc.replace(m_date.group(0), "")
        if m_inv:
            desc = desc.replace(m_inv.group(0), "")
        if m_app:
            desc = desc.replace(m_app.group(0), "")
        desc = re.sub(r"(?:含税金额|价税合计|不含税金额|税额|税率|报销金额|金额)[：:\s¥￥]*[\d,\.%元免税]+", "", desc)
        desc = re.sub(r"[¥￥]\s*[\d,\.]+|[\d,\.]+\s*元", "", desc)
        desc = re.sub(r"[，,；;：:\s]+", " ", desc).strip(" -，,；;：:")

    rec: dict[str, Any] = {
        "date": m_date.group(0) if m_date else "",
        "description": desc[:80] if desc else "日常费用报销",
        "invoice_no": m_inv.group(1) if m_inv else "",
        "tax_rate": tax_rate,
        "amount": total_str,
        "amount_excl_tax": m_excl.group(1) if m_excl else None,
        "tax_amount": m_tax.group(1) if m_tax else None,
        "applicant": m_app.group(1) if m_app else default_applicant,
    }
    return _normalize_item(rec, default_applicant, default_year)


def parse_raw_text_input(path: Path, default_applicant: str, default_year: int) -> tuple[dict[str, str], list[dict[str, Any]]]:
    raw = path.read_text(encoding="utf-8-sig")
    meta: dict[str, str] = {}

    m_dept = re.search(r"(?:部门|所属部门)[：:\s]*([\u4e00-\u9fffA-Za-z0-9\-]{2,24})", raw)
    if m_dept:
        meta["department"] = m_dept.group(1).strip()
    m_period = re.search(r"(?:周期|报销周期)[：:\s]*([^\n]+)", raw)
    if m_period:
        meta["period"] = m_period.group(1).strip()

    # Detect multi-line invoice blocks separated by blank lines or --- first;
    # if a block contains multiple standalone bullet lines with amounts, split line-by-line!
    items: list[dict[str, Any]] = []
    blocks = re.split(r"\n\s*(?:---+|\s*)\n", raw)
    for blk in blocks:
        blk = blk.strip()
        if not blk:
            continue
        lines = [ln.strip() for ln in blk.splitlines() if ln.strip()]
        # Check if this block is a single multi-line invoice card (e.g., key: value lines)
        amount_lines = [ln for ln in lines if RE_TXT_TOTAL.search(ln) or RE_TXT_EXCL.search(ln)]
        has_invoice_card_keys = any(
            re.match(r"^(?:开票日期|项目名称|价税合计|发票号码|税额|不含税金额)[：:]", ln)
            for ln in lines
        )
        if has_invoice_card_keys and len(lines) <= 12:
            parsed = _extract_item_from_chunk("\n".join(lines), default_applicant, default_year)
            if parsed:
                items.append(parsed)
        elif len(amount_lines) > 1 or not has_invoice_card_keys:
            for ln in lines:
                parsed = _extract_item_from_chunk(ln, default_applicant, default_year)
                if parsed:
                    items.append(parsed)
        else:
            parsed = _extract_item_from_chunk("\n".join(lines), default_applicant, default_year)
            if parsed:
                items.append(parsed)

    return meta, items


# ---------------------------------------------------------------------------
# Excel Workbook Generator (Two Finance-Ready Sheets with Live Formulas)
# ---------------------------------------------------------------------------


def _display_width(text: str) -> float:
    w = 0.0
    for ch in str(text):
        w += 2.15 if ord(ch) > 127 else 1.1
    return w


def build_expense_workbook(
    items: list[dict[str, Any]],
    meta: dict[str, str],
    out_xlsx: Path,
) -> dict[str, Any]:
    if not items:
        raise ValueError("未解析到任何有效报销明细记录，无法生成报销表。")

    ox = _require_openpyxl()
    wb = ox["openpyxl"].Workbook()
    Font = ox["Font"]
    PatternFill = ox["PatternFill"]
    Alignment = ox["Alignment"]
    Border = ox["Border"]
    Side = ox["Side"]
    get_column_letter = ox["get_column_letter"]

    # Detect duplicate invoice numbers
    inv_counts = Counter(it["invoice_no"] for it in items if it["invoice_no"])
    duplicate_invoices = sorted([inv for inv, cnt in inv_counts.items() if cnt >= 2])
    dup_set = set(duplicate_invoices)
    for it in items:
        it["is_duplicate_invoice"] = bool(it["invoice_no"] and it["invoice_no"] in dup_set)
        if it["is_duplicate_invoice"]:
            prefix = "⚠ 重复发票号"
            it["notes"] = f"{prefix}；{it['notes']}" if it["notes"] else prefix

    # Styles
    font_family = "微软雅黑"
    thin_side = Side(style="thin", color="CBD5E1")
    med_navy = Side(style="medium", color="1E3A8A")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(left=thin_side, right=thin_side, top=med_navy, bottom=med_navy)

    fill_header = PatternFill("solid", fgColor="1E3A8A")
    fill_subhdr = PatternFill("solid", fgColor="EEF2FF")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_total = PatternFill("solid", fgColor="E0E7FF")
    fill_warn = PatternFill("solid", fgColor="FFF3CD")
    fill_ok_badge = PatternFill("solid", fgColor="DCFCE7")
    fill_warn_badge = PatternFill("solid", fgColor="FEE2E2")

    f_title = Font(name=font_family, size=16, bold=True, color="1E3A8A")
    f_header = Font(name=font_family, size=10, bold=True, color="FFFFFF")
    f_label = Font(name=font_family, size=10, bold=True, color="1E293B")
    f_body = Font(name=font_family, size=10, color="0F172A")
    f_total = Font(name=font_family, size=10, bold=True, color="1E3A8A")
    f_warn = Font(name=font_family, size=10, bold=True, color="B91C1C")
    f_ok = Font(name=font_family, size=10, bold=True, color="166534")

    al_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_right = Alignment(horizontal="right", vertical="center")

    fmt_rmb = "¥#,##0.00"
    fmt_pct = "0.0%"

    # -----------------------------------------------------------------------
    # Sheet 1: 报销汇总 & Sheet 2: 报销明细
    # -----------------------------------------------------------------------
    ws_sum = wb.active
    ws_sum.title = "报销汇总"
    ws_det = wb.create_sheet(title="报销明细")

    # Populate Sheet 2 (报销明细) first so we know exact row range
    det_headers = [
        "序号",
        "消费日期",
        "费用类别",
        "事由说明",
        "发票号码",
        "税率",
        "不含税金额",
        "税额",
        "含税金额",
        "报销人",
        "备注与异常预警",
    ]
    ws_det.row_dimensions[1].height = 28
    for col_idx, h in enumerate(det_headers, start=1):
        c = ws_det.cell(row=1, column=col_idx, value=h)
        c.font = f_header
        c.fill = fill_header
        c.alignment = al_center
        c.border = border_all

    for idx, it in enumerate(items, start=1):
        r = idx + 1
        ws_det.row_dimensions[r].height = 24
        is_dup = it["is_duplicate_invoice"]
        row_fill = fill_warn if is_dup else (fill_zebra if idx % 2 == 0 else None)

        if it["formula_mode"] == "from_excl_tax":
            val_g: Any = float(it["amount_excl_tax"])
            val_h: Any = float(it["tax_amount"])
            val_i: Any = f"=ROUND(G{r}+H{r},2)"
        else:
            val_i = float(it["amount"])
            val_g = f"=ROUND(I{r}/(1+F{r}),2)"
            val_h = f"=ROUND(I{r}-G{r},2)"

        row_values = [
            idx,
            it["date"],
            it["category"],
            it["description"],
            it["invoice_no"],
            float(it["tax_rate"]),
            val_g,
            val_h,
            val_i,
            it["applicant"],
            it["notes"],
        ]
        for col_idx, val in enumerate(row_values, start=1):
            c = ws_det.cell(row=r, column=col_idx, value=val)
            c.font = f_warn if (col_idx == 11 and "⚠" in str(val)) else f_body
            c.border = border_all
            if row_fill is not None:
                c.fill = row_fill

            if col_idx in (1, 2, 3, 10):
                c.alignment = al_center
            elif col_idx == 5:
                c.alignment = al_center
                c.number_format = "@"
            elif col_idx == 6:
                c.alignment = al_right
                c.number_format = fmt_pct
            elif col_idx in (7, 8, 9):
                c.alignment = al_right
                c.number_format = fmt_rmb
            else:
                c.alignment = al_left

    last_data_row = len(items) + 1
    det_total_row = last_data_row + 1
    ws_det.row_dimensions[det_total_row].height = 26

    ws_det.cell(row=det_total_row, column=1, value="合计")
    ws_det.cell(row=det_total_row, column=4, value=f"共 {len(items)} 笔明细")
    ws_det.cell(row=det_total_row, column=7, value=f"=SUM(G2:G{last_data_row})")
    ws_det.cell(row=det_total_row, column=8, value=f"=SUM(H2:H{last_data_row})")
    ws_det.cell(row=det_total_row, column=9, value=f"=SUM(I2:I{last_data_row})")
    for col_idx in range(1, 12):
        c = ws_det.cell(row=det_total_row, column=col_idx)
        c.font = f_total
        c.fill = fill_total
        c.border = border_total
        if col_idx in (7, 8, 9):
            c.alignment = al_right
            c.number_format = fmt_rmb
        elif col_idx == 1:
            c.alignment = al_center
        else:
            c.alignment = al_left

    ws_det.freeze_panes = "A2"
    ws_det.auto_filter.ref = f"A1:K{last_data_row}"
    ws_det.page_setup.orientation = ws_det.ORIENTATION_LANDSCAPE
    ws_det.page_setup.fitToWidth = 1
    ws_det.page_setup.fitToHeight = 0
    ws_det.sheet_properties.pageSetUpPr.fitToPage = True

    # Auto-fit Sheet 2 column widths (accounting for CJK double width)
    det_min_widths = [8, 13, 14, 28, 24, 9, 14, 13, 14, 11, 22]
    for col_idx in range(1, 12):
        max_w = det_min_widths[col_idx - 1]
        for r in range(1, det_total_row + 1):
            val = ws_det.cell(row=r, column=col_idx).value
            if val is None or str(val).startswith("="):
                continue
            max_w = max(max_w, min(48, _display_width(str(val)) + 3))
        ws_det.column_dimensions[get_column_letter(col_idx)].width = round(max_w, 1)

    # -----------------------------------------------------------------------
    # Populate Sheet 1: 报销汇总
    # -----------------------------------------------------------------------
    ws_sum.merge_cells("A1:G1")
    ws_sum.row_dimensions[1].height = 34
    t_cell = ws_sum["A1"]
    t_cell.value = "费用报销汇总表"
    t_cell.font = f_title
    t_cell.alignment = al_center

    applicants_seen = sorted({it["applicant"] for it in items if it["applicant"]})
    applicant_disp = meta.get("applicant") or ("、".join(applicants_seen) if applicants_seen else "待确认")
    dept_disp = meta.get("department") or "待确认"
    dates_seen = sorted([it["date"] for it in items if it["date"]])
    default_period = f"{dates_seen[0]} 至 {dates_seen[-1]}" if dates_seen else "待确认"
    period_disp = meta.get("period") or default_period
    apply_date = meta.get("apply_date") or dt.date.today().isoformat()

    status_text = (
        f"⚠ 发现 {len(duplicate_invoices)} 个重复发票号（{', '.join(duplicate_invoices)}），请复核明细页高亮行"
        if duplicate_invoices
        else "✅ 发票号校验正常（未发现重复发票号）"
    )

    meta_rows = [
        ("报销人", applicant_disp, "所属部门", dept_disp),
        ("报销周期", period_disp, "制表日期", apply_date),
    ]
    for idx, (k1, v1, k2, v2) in enumerate(meta_rows, start=3):
        ws_sum.row_dimensions[idx].height = 24
        ws_sum.cell(row=idx, column=1, value=k1).font = f_label
        ws_sum.cell(row=idx, column=1).fill = fill_subhdr
        ws_sum.cell(row=idx, column=1).alignment = al_center

        ws_sum.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=3)
        ws_sum.cell(row=idx, column=2, value=v1).font = f_body
        ws_sum.cell(row=idx, column=2).alignment = al_left

        ws_sum.cell(row=idx, column=4, value=k2).font = f_label
        ws_sum.cell(row=idx, column=4).fill = fill_subhdr
        ws_sum.cell(row=idx, column=4).alignment = al_center

        ws_sum.merge_cells(start_row=idx, start_column=5, end_row=idx, end_column=7)
        ws_sum.cell(row=idx, column=5, value=v2).font = f_body
        ws_sum.cell(row=idx, column=5).alignment = al_left

        for col_idx in range(1, 8):
            ws_sum.cell(row=idx, column=col_idx).border = border_all

    # Row 5: Invoice audit status banner
    ws_sum.row_dimensions[5].height = 24
    ws_sum.cell(row=5, column=1, value="发票校验").font = f_label
    ws_sum.cell(row=5, column=1).fill = fill_subhdr
    ws_sum.cell(row=5, column=1).alignment = al_center
    ws_sum.merge_cells("B5:G5")
    st_cell = ws_sum["B5"]
    st_cell.value = status_text
    st_cell.font = f_warn if duplicate_invoices else f_ok
    st_cell.fill = fill_warn_badge if duplicate_invoices else fill_ok_badge
    st_cell.alignment = al_left
    for col_idx in range(1, 8):
        ws_sum.cell(row=5, column=col_idx).border = border_all

    # Category summary table starts at Row 7
    sum_header_row = 7
    ws_sum.row_dimensions[sum_header_row].height = 28
    sum_headers = [
        "序号",
        "费用类别",
        "单据笔数",
        "不含税金额",
        "税额",
        "含税金额小计",
        "费用占比",
    ]
    for col_idx, h in enumerate(sum_headers, start=1):
        c = ws_sum.cell(row=sum_header_row, column=col_idx, value=h)
        c.font = f_header
        c.fill = fill_header
        c.alignment = al_center
        c.border = border_all

    present_cats = [c for c in CANONICAL_CATEGORIES if any(it["category"] == c for it in items)]
    extra_cats = sorted({it["category"] for it in items if it["category"] not in CANONICAL_CATEGORIES})
    ordered_cats = present_cats + extra_cats

    cat_start_row = sum_header_row + 1
    cat_end_row = cat_start_row + len(ordered_cats) - 1
    sum_total_row = cat_end_row + 1

    cat_range = f"'报销明细'!$C$2:$C${last_data_row}"
    excl_range = f"'报销明细'!$G$2:$G${last_data_row}"
    tax_range = f"'报销明细'!$H$2:$H${last_data_row}"
    tot_range = f"'报销明细'!$I$2:$I${last_data_row}"

    for idx, cat in enumerate(ordered_cats, start=1):
        r = cat_start_row + idx - 1
        ws_sum.row_dimensions[r].height = 24
        row_fill = fill_zebra if idx % 2 == 0 else None

        vals = [
            idx,
            cat,
            f"=COUNTIF({cat_range},B{r})",
            f"=SUMIF({cat_range},B{r},{excl_range})",
            f"=SUMIF({cat_range},B{r},{tax_range})",
            f"=SUMIF({cat_range},B{r},{tot_range})",
            f"=IF($F${sum_total_row}=0,0,F{r}/$F${sum_total_row})",
        ]
        for col_idx, val in enumerate(vals, start=1):
            c = ws_sum.cell(row=r, column=col_idx, value=val)
            c.font = f_body
            c.border = border_all
            if row_fill is not None:
                c.fill = row_fill
            if col_idx in (1, 2):
                c.alignment = al_center
            elif col_idx == 3:
                c.alignment = al_center
                c.number_format = "#,##0"
            elif col_idx in (4, 5, 6):
                c.alignment = al_right
                c.number_format = fmt_rmb
            else:
                c.alignment = al_right
                c.number_format = fmt_pct

    # Summary Total Row
    ws_sum.row_dimensions[sum_total_row].height = 26
    total_vals = [
        "合计",
        "",
        f"=SUM(C{cat_start_row}:C{cat_end_row})",
        f"=SUM(D{cat_start_row}:D{cat_end_row})",
        f"=SUM(E{cat_start_row}:E{cat_end_row})",
        f"=SUM(F{cat_start_row}:F{cat_end_row})",
        f"=SUM(G{cat_start_row}:G{cat_end_row})",
    ]
    for col_idx, val in enumerate(total_vals, start=1):
        c = ws_sum.cell(row=sum_total_row, column=col_idx, value=val)
        c.font = f_total
        c.fill = fill_total
        c.border = border_total
        if col_idx in (1, 2, 3):
            c.alignment = al_center
            if col_idx == 3:
                c.number_format = "#,##0"
        elif col_idx in (4, 5, 6):
            c.alignment = al_right
            c.number_format = fmt_rmb
        else:
            c.alignment = al_right
            c.number_format = fmt_pct

    # Compute exact Python totals for RMB uppercase & summary JSON
    grand_excl = sum((it["amount_excl_tax"] for it in items), Decimal("0.00"))
    grand_tax = sum((it["tax_amount"] for it in items), Decimal("0.00"))
    grand_total = sum((it["amount"] for it in items), Decimal("0.00"))
    rmb_upper = rmb_to_uppercase(grand_total)

    # Uppercase RMB Row
    rmb_row = sum_total_row + 1
    ws_sum.row_dimensions[rmb_row].height = 26
    ws_sum.cell(row=rmb_row, column=1, value="金额大写").font = f_label
    ws_sum.cell(row=rmb_row, column=1).fill = fill_subhdr
    ws_sum.cell(row=rmb_row, column=1).alignment = al_center
    ws_sum.merge_cells(start_row=rmb_row, start_column=2, end_row=rmb_row, end_column=7)
    ws_sum.cell(row=rmb_row, column=2, value=f"人民币 {rmb_upper}（¥{grand_total:,.2f}）").font = f_total
    ws_sum.cell(row=rmb_row, column=2).alignment = al_left
    for col_idx in range(1, 8):
        ws_sum.cell(row=rmb_row, column=col_idx).border = border_all

    # Approval Sign-off Row
    sign_row = rmb_row + 2
    ws_sum.row_dimensions[sign_row].height = 30
    sign_labels = [
        (1, 2, "申请人签字："),
        (3, 4, "部门负责人审批："),
        (5, 5, "财务复核："),
        (6, 7, "总经理审批："),
    ]
    for c1, c2, lbl in sign_labels:
        if c2 > c1:
            ws_sum.merge_cells(start_row=sign_row, start_column=c1, end_row=sign_row, end_column=c2)
        sc = ws_sum.cell(row=sign_row, column=c1, value=lbl)
        sc.font = f_label
        sc.alignment = al_left
        for cc in range(c1, c2 + 1):
            ws_sum.cell(row=sign_row, column=cc).border = border_all

    # Column widths for Sheet 1
    sum_widths = [12, 18, 12, 16, 14, 16, 12]
    for col_idx, w in enumerate(sum_widths, start=1):
        ws_sum.column_dimensions[get_column_letter(col_idx)].width = w

    ws_sum.page_setup.orientation = ws_sum.ORIENTATION_LANDSCAPE
    ws_sum.page_setup.fitToWidth = 1
    ws_sum.page_setup.fitToHeight = 1
    ws_sum.sheet_properties.pageSetUpPr.fitToPage = True

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))

    # Build category breakdown summary dict
    cat_breakdown = []
    for cat in ordered_cats:
        sub = [it for it in items if it["category"] == cat]
        cat_breakdown.append(
            {
                "category": cat,
                "count": len(sub),
                "amount_excl_tax": float(sum((x["amount_excl_tax"] for x in sub), Decimal("0.00"))),
                "tax_amount": float(sum((x["tax_amount"] for x in sub), Decimal("0.00"))),
                "amount": float(sum((x["amount"] for x in sub), Decimal("0.00"))),
            }
        )

    return {
        "output_xlsx": str(out_xlsx),
        "meta": {
            "applicant": applicant_disp,
            "department": dept_disp,
            "period": period_disp,
            "apply_date": apply_date,
        },
        "item_count": len(items),
        "total_excl_tax": float(grand_excl),
        "total_tax": float(grand_tax),
        "total_amount": float(grand_total),
        "rmb_uppercase": rmb_upper,
        "duplicate_invoices": duplicate_invoices,
        "categories": cat_breakdown,
    }


def export_flat_csv(items: list[dict[str, Any]], out_csv: Path) -> None:
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    headers = [
        "序号",
        "消费日期",
        "费用类别",
        "事由说明",
        "发票号码",
        "税率",
        "不含税金额",
        "税额",
        "含税金额",
        "报销人",
        "备注与异常预警",
    ]
    with out_csv.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh)
        writer.writerow(headers)
        for idx, it in enumerate(items, start=1):
            writer.writerow(
                [
                    idx,
                    it["date"],
                    it["category"],
                    it["description"],
                    it["invoice_no"],
                    f"{float(it['tax_rate']) * 100:.1f}%",
                    f"{it['amount_excl_tax']:.2f}",
                    f"{it['tax_amount']:.2f}",
                    f"{it['amount']:.2f}",
                    it["applicant"],
                    it["notes"],
                ]
            )


# ---------------------------------------------------------------------------
# CLI Entry Point
# ---------------------------------------------------------------------------


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="build-expense-xlsx.py",
        description="中文报销明细汇总与带公式 .xlsx 生成工具（支持 JSON / CSV / 原始中文发票文本）",
    )
    p.add_argument("--input", "-i", required=True, help="输入文件路径（.json / .csv / .txt）")
    p.add_argument("--output", "-o", required=True, help="输出 .xlsx 文件路径")
    p.add_argument(
        "--input-format",
        choices=["auto", "json", "csv", "text"],
        default="auto",
        help="输入格式（默认按扩展名自动识别）",
    )
    p.add_argument("--applicant", default="", help="默认报销人姓名（覆盖元数据）")
    p.add_argument("--department", default="", help="所属部门（覆盖元数据）")
    p.add_argument("--period", default="", help="报销周期（覆盖元数据）")
    p.add_argument("--apply-date", default="", help="制表/申请日期（YYYY-MM-DD）")
    p.add_argument("--export-csv", help="可选：同步导出无汇总行的平面财务导入 CSV")
    p.add_argument("--summary-json", help="可选：保存结构化汇总与异常预警 JSON")
    return p


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    in_path = Path(args.input)
    if not in_path.exists():
        print(f"错误：输入文件不存在：{in_path}", file=sys.stderr)
        return 2

    fmt = args.input_format
    if fmt == "auto":
        ext = in_path.suffix.lower()
        fmt = "json" if ext == ".json" else ("csv" if ext == ".csv" else "text")

    default_year = dt.date.today().year
    try:
        if fmt == "json":
            meta, items = parse_json_input(in_path, args.applicant, default_year)
        elif fmt == "csv":
            meta, items = parse_csv_input(in_path, args.applicant, default_year)
        else:
            meta, items = parse_raw_text_input(in_path, args.applicant, default_year)
    except Exception as exc:
        print(f"错误：解析输入失败：{exc}", file=sys.stderr)
        return 2

    if args.applicant:
        meta["applicant"] = args.applicant
    if args.department:
        meta["department"] = args.department
    if args.period:
        meta["period"] = args.period
    if args.apply_date:
        meta["apply_date"] = args.apply_date

    try:
        summary = build_expense_workbook(items, meta, Path(args.output))
    except Exception as exc:
        print(f"错误：生成报销工作簿失败：{exc}", file=sys.stderr)
        return 2

    if args.export_csv:
        export_flat_csv(items, Path(args.export_csv))
        summary["export_csv"] = str(args.export_csv)

    if args.summary_json:
        s_out = Path(args.summary_json)
        s_out.parent.mkdir(parents=True, exist_ok=True)
        s_out.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    # Print concise human-readable summary
    print(f"已生成财务标准报销表：{summary['output_xlsx']}")
    print(
        f"- 报销笔数：{summary['item_count']} 笔｜不含税：¥{summary['total_excl_tax']:,.2f}｜"
        f"税额：¥{summary['total_tax']:,.2f}｜含税合计：¥{summary['total_amount']:,.2f}（人民币{summary['rmb_uppercase']}）"
    )
    if summary["duplicate_invoices"]:
        print(f"- ⚠ 重复发票号预警：{', '.join(summary['duplicate_invoices'])}")
    else:
        print("- 发票号校验：无重复发票号")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
