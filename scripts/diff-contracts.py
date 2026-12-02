#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "python-docx>=1.1.0",
#   "pypdf>=5.0.0",
# ]
# ///
"""Deterministic Chinese contract diffing tool (DOCX & PDF).

Extracts paragraphs and tables in reading order, strips header/footer/page-number
and whitespace/punctuation noise, aligns clauses intelligently across insertions,
deletions, and renumbering, flags six core legal/commercial risk dimensions plus
numeric/negation/party shifts, and emits Markdown and JSON reports with a
mandatory legal disclaimer.
"""

from __future__ import annotations

import argparse
import difflib
import json
import re
import sys
import warnings
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

DISCLAIMER_TEXT = (
    "本合同差异比对结果仅供参考、不构成正式法律意见。"
    "本工具仅作辅助初筛，不提供正式法律合规担保；涉及重大金额、核心权益及合同签署前，请务必由执业律师或专业法务人员审核确认。"
)


def _require_docx():
    try:
        from docx import Document
        from docx.table import Table
        from docx.text.paragraph import Paragraph

        return Document, Paragraph, Table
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
# Document Extraction (DOCX paragraphs + tables, PDF with noise & scan checks)
# ---------------------------------------------------------------------------

RE_PAGE_NUM_LINE = re.compile(
    r"^(?:"
    r"第\s*\d+\s*页(?:\s*[/／共]\s*\d+\s*页?)?|"
    r"Page\s+\d+(?:\s+of\s+\d+)?|"
    r"[—\-–]\s*\d+\s*[—\-–]|"
    r"\d+\s*/\s*\d+|"
    r"\d{1,3}"
    r")$",
    re.IGNORECASE,
)

RE_TOP_CLAUSE = re.compile(
    r"^(第[一二三四五六七八九十百零〇\d]+条)(?:\s*[：:、.\s]*(.*))?$"
)
RE_CN_SECTION = re.compile(r"^([一二三四五六七八九十]{1,3}、)(.+)$")
RE_SUB_CLAUSE = re.compile(r"^(\d+\.\d+(?:\.\d+)?)(?:[\s、．\.]+|(?=\D))(.+)$")


def _extract_docx_blocks(path: Path) -> list[dict[str, str]]:
    Document, Paragraph, Table = _require_docx()
    doc = Document(str(path))
    blocks: list[dict[str, str]] = []

    for child in doc.element.body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            para = Paragraph(child, doc)
            txt = para.text.strip()
            if txt and not RE_PAGE_NUM_LINE.match(txt):
                blocks.append({"kind": "paragraph", "text": txt})
        elif tag == "tbl":
            tbl = Table(child, doc)
            for row_idx, row in enumerate(tbl.rows, start=1):
                cells_text: list[str] = []
                seen_tc = set()
                for cell in row.cells:
                    tc_id = id(cell._tc)
                    if tc_id in seen_tc:
                        continue
                    seen_tc.add(tc_id)
                    ct = re.sub(r"\s+", " ", cell.text.strip())
                    cells_text.append(ct)
                if any(cells_text):
                    blocks.append(
                        {
                            "kind": "table_row",
                            "row_index": str(row_idx),
                            "text": "[表格行] " + " | ".join(cells_text),
                        }
                    )
    return blocks


def _normalize_header_footer_key(line: str) -> str:
    return re.sub(r"\d+", "#", re.sub(r"\s+", "", line)).strip()


def _extract_pdf_blocks(path: Path) -> list[dict[str, str]]:
    pymupdf = _import_pymupdf()
    pypdf = _import_pypdf()
    if pymupdf is None and pypdf is None:
        print(
            "解析 PDF 需要 pypdf 或 PyMuPDF。请先运行：pip install -r requirements.txt",
            file=sys.stderr,
        )
        raise SystemExit(2)

    pages_lines: list[list[str]] = []
    if pymupdf is not None:
        with pymupdf.open(str(path)) as doc:
            for page in doc:
                txt = page.get_text("text") or ""
                pages_lines.append([ln.strip() for ln in txt.splitlines() if ln.strip()])
    else:
        reader = pypdf.PdfReader(str(path))
        for page in reader.pages:
            txt = page.extract_text() or ""
            pages_lines.append([ln.strip() for ln in txt.splitlines() if ln.strip()])

    page_count = len(pages_lines)
    total_non_ws = sum(len(re.sub(r"\s+", "", ln)) for p in pages_lines for ln in p)
    if page_count > 0 and (total_non_ws / page_count) < 20:
        raise RuntimeError(
            f"检测到疑似扫描件/纯图片 PDF（{path.name} 共 {page_count} 页，平均每页可提取文本不足 20 字），"
            "请先进行 OCR 识别后再执行合同比对。"
        )

    # Detect repeated headers/footers across pages
    edge_counter: Counter[str] = Counter()
    if page_count >= 2:
        for p_lines in pages_lines:
            edges = set()
            for ln in p_lines[:2] + p_lines[-2:]:
                key = _normalize_header_footer_key(ln)
                if key and len(key) <= 60:
                    edges.add(key)
            for k in edges:
                edge_counter[k] += 1
    repeated_edges = {
        k for k, cnt in edge_counter.items() if cnt >= max(2, (page_count + 1) // 2)
    }

    raw_lines: list[str] = []
    for p_lines in pages_lines:
        for i, ln in enumerate(p_lines):
            if RE_PAGE_NUM_LINE.match(ln):
                continue
            if (i < 2 or i >= len(p_lines) - 2) and _normalize_header_footer_key(ln) in repeated_edges:
                continue
            raw_lines.append(ln)

    # Rejoin PDF soft-wrapped lines intelligently
    merged: list[str] = []
    for ln in raw_lines:
        is_new_unit = bool(
            RE_TOP_CLAUSE.match(ln)
            or RE_CN_SECTION.match(ln)
            or RE_SUB_CLAUSE.match(ln)
            or ln.startswith(("甲方", "乙方", "丙方", "合同编号", "签订日期", "签订地点", "附件", "[表格"))
            or ("|" in ln and ln.count("|") >= 2)
        )
        if not merged or is_new_unit:
            merged.append(ln)
            continue

        prev = merged[-1]
        prev_is_heading = bool(
            (RE_TOP_CLAUSE.match(prev) or RE_CN_SECTION.match(prev)) and len(prev) <= 28
        )
        prev_ended = prev.endswith(("。", "！", "？", "；", "：", ":", ".", "）", ")"))
        # If previous line is a short header/title or complete sentence, keep separate
        if prev_is_heading or (prev_ended and len(prev) >= 8) or len(prev) <= 18:
            merged.append(ln)
        else:
            # Join wrapped CJK line cleanly without extra space
            if re.search(r"[A-Za-z0-9]$", prev) and re.match(r"^[A-Za-z0-9]", ln):
                merged[-1] = prev + " " + ln
            else:
                merged[-1] = prev + ln

    blocks: list[dict[str, str]] = []
    for ln in merged:
        if ln.startswith("[表格行]"):
            blocks.append({"kind": "table_row", "text": ln})
        elif "|" in ln and ln.count("|") >= 2:
            blocks.append({"kind": "table_row", "text": "[表格行] " + ln})
        else:
            blocks.append({"kind": "paragraph", "text": ln})
    return blocks


def extract_document_blocks(path: Path) -> list[dict[str, str]]:
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return _extract_docx_blocks(path)
    if suffix == ".pdf":
        return _extract_pdf_blocks(path)
    raise ValueError(f"不支持的合同文件格式：{suffix}（仅支持 .docx 与 .pdf）")


# ---------------------------------------------------------------------------
# Noise Normalization & Clause Segmentation
# ---------------------------------------------------------------------------

# Strip whitespace and pure formatting punctuation EXCEPT decimal points between digits,
# negative signs before digits, %, ‰, ¥, ￥, $.
_NOISE_PUNCT_RE = re.compile(
    r"[\s\u3000\u200b\ufeff，,。；;：:！!？?、（）()【】\[\]《》<>“”‘’\"'—–·•~～/\\|]+"
)


def normalize_for_compare(text: str) -> str:
    """Normalize text for noise-insensitive comparison while preserving all numbers & legal words."""
    s = text.replace("[表格行]", "")
    # Protect decimal points like 10.5 and negative numbers like -5
    s = re.sub(r"(?<=\d)\.(?=\d)", "__DEC__", s)
    s = re.sub(r"(?<!\w)-(?=\d)", "__NEG__", s)
    # Remove stray periods and hyphens not part of numbers
    s = s.replace(".", "").replace("-", "")
    s = _NOISE_PUNCT_RE.sub("", s)
    s = s.replace("__DEC__", ".").replace("__NEG__", "-")
    return s.lower()


def strip_clause_prefix(text: str) -> tuple[str, str]:
    """Return (clause_prefix, remaining_body)."""
    s = text.strip()
    m = RE_TOP_CLAUSE.match(s)
    if m:
        return m.group(1), (m.group(2) or "").strip()
    m = RE_SUB_CLAUSE.match(s)
    if m:
        return m.group(1), m.group(2).strip()
    m = RE_CN_SECTION.match(s)
    if m:
        return m.group(1), m.group(2).strip()
    return "", s


@dataclass
class ClauseUnit:
    uid: int
    label: str  # e.g., "第三条 费用与付款方式 > 3.1" or "第四条 违约责任"
    parent_title: str
    clause_num: str
    kind: str  # preamble | clause | sub_clause | table_row
    raw_text: str
    norm_full: str
    norm_body: str


def segment_into_clauses(blocks: list[dict[str, str]]) -> list[ClauseUnit]:
    """Group extracted blocks into atomic, aligned clause units."""
    units: list[ClauseUnit] = []
    cur_parent = "前言与签约主体"
    table_seq_in_parent = 0

    def _push(label: str, parent: str, num: str, kind: str, text: str):
        _, body = strip_clause_prefix(text)
        body_for_norm = body if body else text
        units.append(
            ClauseUnit(
                uid=len(units),
                label=label,
                parent_title=parent,
                clause_num=num,
                kind=kind,
                raw_text=text.strip(),
                norm_full=normalize_for_compare(text),
                norm_body=normalize_for_compare(body_for_norm),
            )
        )

    i = 0
    n = len(blocks)
    while i < n:
        blk = blocks[i]
        txt = blk["text"].strip()
        kind = blk["kind"]

        if kind == "table_row":
            table_seq_in_parent += 1
            label = f"{cur_parent} > 表格第{table_seq_in_parent}行"
            _push(label, cur_parent, f"table-{table_seq_in_parent}", "table_row", txt)
            i += 1
            continue

        m_top = RE_TOP_CLAUSE.match(txt)
        m_sec = RE_CN_SECTION.match(txt)
        m_sub = RE_SUB_CLAUSE.match(txt)

        if m_top or m_sec:
            c_num = m_top.group(1) if m_top else m_sec.group(1)
            c_rest = (m_top.group(2) if m_top else m_sec.group(2)) or ""
            # Short heading line (<= 30 chars without sentence-ending period) acts as parent title
            if len(txt) <= 32 and not txt.endswith("。"):
                cur_parent = f"{c_num} {c_rest}".strip() if c_rest else c_num
                table_seq_in_parent = 0
                # Look ahead: if next block is NOT a sub-clause and NOT a top clause and NOT a table,
                # merge directly into this clause unit!
                body_parts = [txt]
                j = i + 1
                has_sub = False
                while j < n:
                    nxt = blocks[j]
                    ntxt = nxt["text"].strip()
                    if nxt["kind"] == "table_row":
                        break
                    if RE_TOP_CLAUSE.match(ntxt) or RE_CN_SECTION.match(ntxt):
                        break
                    if RE_SUB_CLAUSE.match(ntxt):
                        has_sub = True
                        break
                    body_parts.append(ntxt)
                    j += 1
                if len(body_parts) > 1:
                    _push(cur_parent, cur_parent, c_num, "clause", "\n".join(body_parts))
                    i = j
                    continue
                elif has_sub:
                    # Parent header introduces sub-clauses; sub-clauses will carry cur_parent
                    i += 1
                    continue
                else:
                    _push(cur_parent, cur_parent, c_num, "clause", txt)
                    i += 1
                    continue
            else:
                # Single-line full clause (e.g., "第五条 知识产权归属……。")
                short_title = c_rest[:16].split("。")[0].split("，")[0]
                cur_parent = f"{c_num} {short_title}".strip()
                table_seq_in_parent = 0
                _push(cur_parent, cur_parent, c_num, "clause", txt)
                i += 1
                continue

        if m_sub:
            sub_num = m_sub.group(1)
            label = f"{cur_parent} > {sub_num}"
            _push(label, cur_parent, sub_num, "sub_clause", txt)
            i += 1
            continue

        # Preamble or standalone paragraph inside current section
        if cur_parent == "前言与签约主体":
            label = f"前言与签约主体（第{len(units) + 1}项）"
            _push(label, cur_parent, "", "preamble", txt)
        else:
            label = f"{cur_parent}（续段）"
            _push(label, cur_parent, "", "clause", txt)
        i += 1

    return units


# ---------------------------------------------------------------------------
# Smart Clause Alignment (handles insert/delete/renumber without cascade drift)
# ---------------------------------------------------------------------------


def _similarity(a: str, b: str) -> float:
    if not a and not b:
        return 1.0
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    return difflib.SequenceMatcher(None, a, b).ratio()


def align_clauses(
    old_units: list[ClauseUnit], new_units: list[ClauseUnit]
) -> list[tuple[ClauseUnit | None, ClauseUnit | None, str]]:
    """Align V1 and V2 clause units.

    Returns ordered list of (old_unit, new_unit, change_type) where change_type is one of:
    UNCHANGED | NOISE_ONLY | MODIFIED | ADDED | DELETED.
    """
    matched_old: dict[int, int] = {}
    matched_new: dict[int, int] = {}

    # Pass 1: Exact normalized full text match (greedy in order)
    new_by_norm_full: dict[str, list[int]] = {}
    for j, nu in enumerate(new_units):
        new_by_norm_full.setdefault(nu.norm_full, []).append(j)

    for i, ou in enumerate(old_units):
        cands = new_by_norm_full.get(ou.norm_full)
        if cands:
            for j in cands:
                if j not in matched_new and ou.kind == new_units[j].kind:
                    matched_old[i] = j
                    matched_new[j] = i
                    break

    # Pass 2: Exact normalized body match (handles renumbered clauses!)
    new_by_norm_body: dict[str, list[int]] = {}
    for j, nu in enumerate(new_units):
        if j not in matched_new and len(nu.norm_body) >= 6:
            new_by_norm_body.setdefault(nu.norm_body, []).append(j)

    for i, ou in enumerate(old_units):
        if i in matched_old or len(ou.norm_body) < 6:
            continue
        cands = new_by_norm_body.get(ou.norm_body)
        if cands:
            for j in cands:
                if j not in matched_new and ou.kind == new_units[j].kind:
                    matched_old[i] = j
                    matched_new[j] = i
                    break

    # Pass 3: High-similarity fuzzy matching among remaining unmatched units
    pair_scores: list[tuple[float, int, int]] = []
    for i, ou in enumerate(old_units):
        if i in matched_old:
            continue
        for j, nu in enumerate(new_units):
            if j in matched_new:
                continue
            # Keep table rows matched with table rows, paragraphs with paragraphs
            if (ou.kind == "table_row") != (nu.kind == "table_row"):
                continue
            body_sim = _similarity(ou.norm_body, nu.norm_body)
            title_sim = _similarity(
                normalize_for_compare(ou.parent_title),
                normalize_for_compare(nu.parent_title),
            )
            # Small positional proximity bonus to break ties cleanly
            pos_diff = abs((i / max(1, len(old_units))) - (j / max(1, len(new_units))))
            score = body_sim * 0.78 + title_sim * 0.17 + max(0.0, 1.0 - pos_diff) * 0.05
            # Require meaningful content overlap so unrelated deleted+added clauses aren't forcibly paired
            same_slot = bool(ou.clause_num and ou.clause_num == nu.clause_num and title_sim >= 0.85)
            if body_sim >= 0.42 or (title_sim >= 0.85 and body_sim >= 0.28) or (same_slot and body_sim >= 0.22):
                pair_scores.append((score, i, j))

    pair_scores.sort(key=lambda x: x[0], reverse=True)
    for score, i, j in pair_scores:
        if i in matched_old or j in matched_new:
            continue
        matched_old[i] = j
        matched_new[j] = i

    # Emit aligned sequence preserving natural document order
    aligned: list[tuple[ClauseUnit | None, ClauseUnit | None, str]] = []
    emitted_new: set[int] = set()
    next_new = 0

    for i, ou in enumerate(old_units):
        if i in matched_old:
            j = matched_old[i]
            # Emit any unmatched new clauses appearing strictly before j
            while next_new < j:
                if next_new not in matched_new and next_new not in emitted_new:
                    aligned.append((None, new_units[next_new], "ADDED"))
                    emitted_new.add(next_new)
                next_new += 1

            nu = new_units[j]
            emitted_new.add(j)
            if j >= next_new:
                next_new = j + 1

            if ou.raw_text == nu.raw_text:
                aligned.append((ou, nu, "UNCHANGED"))
            elif ou.norm_full == nu.norm_full:
                aligned.append((ou, nu, "NOISE_ONLY"))
            elif ou.norm_body == nu.norm_body and len(ou.norm_body) >= 6:
                # Only clause number changed due to upstream insertion/deletion -> noise/renumber only
                aligned.append((ou, nu, "NOISE_ONLY"))
            else:
                aligned.append((ou, nu, "MODIFIED"))
        else:
            aligned.append((ou, None, "DELETED"))

    # Emit any trailing newly added clauses
    for j in range(len(new_units)):
        if j not in emitted_new and j not in matched_new:
            aligned.append((None, new_units[j], "ADDED"))

    return aligned


# ---------------------------------------------------------------------------
# Deterministic Risk Tagging & Inline Diff
# ---------------------------------------------------------------------------

RISK_DIMENSION_PATTERNS: list[tuple[str, re.Pattern[str]]] = [
    (
        "金额与税费",
        re.compile(
            r"金额|总价|价款|费用|报价|人民币|RMB|¥|￥|万元|元整|含税|不含税|增值税|税率|税费|专用发票|普通发票|单价|服务费|"
            r"[壹贰叁肆伍陆柒捌玖拾佰仟万亿]{2,}元"
        ),
    ),
    (
        "付款节点",
        re.compile(
            r"付款|支付|首付|预付|尾款|结算|账期|分期|里程碑|节点|验收后|开票|打款|汇款|背靠背|回款"
        ),
    ),
    (
        "违约责任",
        re.compile(
            r"违约|违约金|滞纳金|赔偿|损失|责任上限|赔偿上限|责任限额|免责|日万分之|日千分之|罚息|逾期"
        ),
    ),
    (
        "知识产权",
        re.compile(
            r"知识产权|著作权|版权|专利|商标|源代码|源码|归属|所有权|使用权|许可|授权|衍生|侵权|商业秘密"
        ),
    ),
    (
        "管辖与争议",
        re.compile(
            r"管辖|法院|人民法院|仲裁|仲裁委员会|争议解决|诉讼|原告所在地|被告所在地|住所地|签订地|履行地|适用法律"
        ),
    ),
    (
        "解约与期限",
        re.compile(
            r"解除|终止|单方|提前通知|书面通知|续约|自动续期|有效期|合作期限|服务期限|不可抗力|解约"
        ),
    ),
]

RE_MEDIUM_KEYWORDS = re.compile(r"交付|验收|保密|服务水平|SLA|义务|责任|标准|期限|通知|附件")
RE_NUMBERS = re.compile(
    r"(?:¥|￥|RMB)?\d+(?:,\d{3})*(?:\.\d+)?(?:\s*(?:%|‰|万元|元|个?工作日|个?自然日|日|天|个月|月|年))?|"
    r"[壹贰叁肆伍陆柒捌玖拾佰仟万亿]{2,}元整?|"
    r"日?[十百千万]分之[零一二三四五六七八九十百\d]+"
)
NEGATION_OBLIGATION_WORDS = [
    "不得",
    "不应",
    "无需",
    "免除",
    "不承担",
    "无权",
    "有权",
    "应当",
    "必须",
    "单方",
    "无条件",
    "书面同意",
    "独占",
    "非独占",
    "含税",
    "不含税",
    "工作日",
    "自然日",
]
PARTY_WORDS = ["甲方", "乙方", "丙方", "委托方", "受托方", "买方", "卖方", "原告", "被告"]


def _extract_tokens(text: str, vocab: list[str]) -> Counter[str]:
    c: Counter[str] = Counter()
    for w in vocab:
        cnt = text.count(w)
        if cnt:
            c[w] = cnt
    return c


def analyze_risk(
    old_text: str, new_text: str, change_type: str, context_label: str = ""
) -> dict[str, Any]:
    combined = f"{old_text}\n{new_text}"
    dimensions = [name for name, pat in RISK_DIMENSION_PATTERNS if pat.search(combined)]
    if not dimensions and context_label:
        dimensions = [name for name, pat in RISK_DIMENSION_PATTERNS if pat.search(context_label)]

    signals: list[str] = []
    if change_type == "MODIFIED":
        old_nums = Counter(RE_NUMBERS.findall(old_text))
        new_nums = Counter(RE_NUMBERS.findall(new_text))
        if old_nums != new_nums:
            removed = list((old_nums - new_nums).elements())
            added = list((new_nums - old_nums).elements())
            signals.append(f"数值/金额变动（{', '.join(removed[:4]) or '无'} → {', '.join(added[:4]) or '无'}）")

        old_neg = _extract_tokens(old_text, NEGATION_OBLIGATION_WORDS)
        new_neg = _extract_tokens(new_text, NEGATION_OBLIGATION_WORDS)
        if old_neg != new_neg:
            diff_words = sorted((old_neg ^ new_neg).keys()) if hasattr(old_neg, "__xor__") else sorted(
                {k for k in set(old_neg) | set(new_neg) if old_neg[k] != new_neg[k]}
            )
            signals.append(f"义务/限定词变化（{', '.join(diff_words[:5])}）")

        old_party = _extract_tokens(old_text, PARTY_WORDS)
        new_party = _extract_tokens(new_text, PARTY_WORDS)
        if old_party != new_party:
            p_diff = sorted({k for k in set(old_party) | set(new_party) if old_party[k] != new_party[k]})
            signals.append(f"主体/管辖角色变化（{', '.join(p_diff[:4])}）")
    elif change_type == "ADDED":
        signals.append("新增条款内容")
    elif change_type == "DELETED":
        signals.append("删除原有条款内容")

    if dimensions or signals and any(s.startswith(("数值/金额", "义务/限定", "主体/")) for s in signals):
        risk_level = "高风险"
    elif change_type in ("ADDED", "DELETED") or RE_MEDIUM_KEYWORDS.search(combined):
        risk_level = "中风险"
    else:
        risk_level = "低风险"

    return {
        "risk_level": risk_level,
        "dimensions": dimensions or ["一般条款"],
        "signals": signals,
    }


def make_inline_diff(old_text: str, new_text: str) -> str:
    """Produce concise character/word-level inline diff highlighting exact changes."""
    sm = difflib.SequenceMatcher(None, old_text, new_text)
    parts: list[str] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            seg = old_text[i1:i2]
            if len(seg) > 40:
                parts.append(seg[:16] + "……" + seg[-16:])
            else:
                parts.append(seg)
        elif tag == "delete":
            parts.append(f"~~{old_text[i1:i2]}~~")
        elif tag == "insert":
            parts.append(f"**{new_text[j1:j2]}**")
        elif tag == "replace":
            parts.append(f"~~{old_text[i1:i2]}~~ → **{new_text[j1:j2]}**")
    return "".join(parts)


def _summarize_cell(text: str, limit: int = 80) -> str:
    flat = re.sub(r"\s+", " ", text).strip().replace("|", "\\|")
    if len(flat) <= limit:
        return flat
    return flat[: limit - 1] + "…"


# ---------------------------------------------------------------------------
# Core Diff Pipeline & Report Rendering
# ---------------------------------------------------------------------------

RISK_RANK = {"高风险": 0, "中风险": 1, "低风险": 2}
CHANGE_LABEL = {
    "MODIFIED": "修改",
    "ADDED": "新增",
    "DELETED": "删除",
    "NOISE_ONLY": "纯格式噪音",
    "UNCHANGED": "无变化",
}


def run_contract_diff(
    old_path: Path, new_path: Path, include_noise: bool = False
) -> dict[str, Any]:
    old_blocks = extract_document_blocks(old_path)
    new_blocks = extract_document_blocks(new_path)

    old_units = segment_into_clauses(old_blocks)
    new_units = segment_into_clauses(new_blocks)

    aligned = align_clauses(old_units, new_units)

    substantive_diffs: list[dict[str, Any]] = []
    noise_items: list[dict[str, Any]] = []
    unchanged_count = 0

    for seq_idx, (ou, nu, ctype) in enumerate(aligned):
        if ctype == "UNCHANGED":
            unchanged_count += 1
            continue
        if ctype == "NOISE_ONLY":
            noise_items.append(
                {
                    "clause": (nu.label if nu else ou.label) if (nu or ou) else "",
                    "old_text": ou.raw_text if ou else "",
                    "new_text": nu.raw_text if nu else "",
                }
            )
            if not include_noise:
                continue

        old_txt = ou.raw_text if ou else ""
        new_txt = nu.raw_text if nu else ""
        clause_label = nu.label if nu else (ou.label if ou else f"条款 #{seq_idx + 1}")
        if ou and nu and ou.clause_num and nu.clause_num and ou.clause_num != nu.clause_num:
            clause_label = f"{nu.label}（原 {ou.clause_num}）"

        risk = (
            {"risk_level": "低风险", "dimensions": ["纯格式噪音"], "signals": ["仅空白/标点/编号差异"]}
            if ctype == "NOISE_ONLY"
            else analyze_risk(old_txt, new_txt, ctype, context_label=clause_label)
        )

        inline = (
            make_inline_diff(old_txt, new_txt)
            if ctype == "MODIFIED"
            else (f"**{new_txt}**" if ctype == "ADDED" else f"~~{old_txt}~~")
        )

        substantive_diffs.append(
            {
                "order": seq_idx,
                "clause": clause_label,
                "change_type": ctype,
                "change_type_cn": CHANGE_LABEL[ctype],
                "risk_level": risk["risk_level"],
                "risk_dimensions": risk["dimensions"],
                "signals": risk["signals"],
                "old_text": old_txt,
                "new_text": new_txt,
                "inline_diff": inline,
            }
        )

    # Sort substantive diffs: High risk first, preserving original reading order within same risk tier
    substantive_diffs.sort(key=lambda d: (RISK_RANK.get(d["risk_level"], 9), d["order"]))

    dim_counter: Counter[str] = Counter()
    risk_counter: Counter[str] = Counter()
    change_counter: Counter[str] = Counter()
    for d in substantive_diffs:
        risk_counter[d["risk_level"]] += 1
        change_counter[d["change_type"]] += 1
        for dim in d["risk_dimensions"]:
            if dim != "一般条款":
                dim_counter[dim] += 1

    return {
        "disclaimer": DISCLAIMER_TEXT,
        "old_file": str(old_path),
        "new_file": str(new_path),
        "summary": {
            "v1_clause_count": len(old_units),
            "v2_clause_count": len(new_units),
            "unchanged_count": unchanged_count,
            "noise_only_count": len(noise_items),
            "substantive_count": len(substantive_diffs),
            "modified_count": change_counter["MODIFIED"],
            "added_count": change_counter["ADDED"],
            "deleted_count": change_counter["DELETED"],
            "high_risk_count": risk_counter["高风险"],
            "medium_risk_count": risk_counter["中风险"],
            "low_risk_count": risk_counter["低风险"],
            "hit_dimensions": dict(dim_counter),
        },
        "substantive_diffs": substantive_diffs,
        "noise_only_items": noise_items,
    }


def render_diff_markdown(report: dict[str, Any]) -> str:
    s = report["summary"]
    hit_dims = (
        "、".join(f"{k}({v})" for k, v in s["hit_dimensions"].items())
        if s["hit_dimensions"]
        else "无高危维度命中"
    )
    lines = [
        "# 合同实质差异表",
        "",
        f"> **免责声明**：{report['disclaimer']}",
        "",
        "## 比对摘要",
        "",
        f"- **V1 基准版**：`{report['old_file']}`（共 {s['v1_clause_count']} 个条款/表格单元）",
        f"- **V2 修订版**：`{report['new_file']}`（共 {s['v2_clause_count']} 个条款/表格单元）",
        f"- **实质差异总数**：**{s['substantive_count']}** 处（修改 {s['modified_count']} / 新增 {s['added_count']} / 删除 {s['deleted_count']}）",
        f"- **风险分布**：高风险 **{s['high_risk_count']}** 处 ｜ 中风险 **{s['medium_risk_count']}** 处 ｜ 低风险 **{s['low_risk_count']}** 处",
        f"- **命中核心风险维度**：{hit_dims}",
        f"- **已自动忽略纯格式/标点/编号噪音**：{s['noise_only_count']} 处",
        "",
        "## 实质差异总表",
        "",
    ]

    if not report["substantive_diffs"]:
        lines.append("两版合同在过滤空白与纯标点格式噪音后，未检测到实质条款差异。")
    else:
        lines.extend(
            [
                "| 序号 | 条款编号与名称 | 变更类型 | 风险等级 | 命中风险维度 | V1 原文摘要 | V2 新文摘要 | 实质变动要点 |",
                "| --- | --- | --- | --- | --- | --- | --- | --- |",
            ]
        )
        for idx, d in enumerate(report["substantive_diffs"], start=1):
            dims = " / ".join(d["risk_dimensions"])
            sigs = "；".join(d["signals"]) if d["signals"] else "条款内容实质调整"
            old_sum = _summarize_cell(d["old_text"]) if d["old_text"] else "（无）"
            new_sum = _summarize_cell(d["new_text"]) if d["new_text"] else "（已删除）"
            clause_safe = d["clause"].replace("|", "\\|")
            lines.append(
                f"| {idx} | {clause_safe} | {d['change_type_cn']} | **{d['risk_level']}** | {dims} | {old_sum} | {new_sum} | {sigs} |"
            )

        lines.extend(["", "## 逐条差异详情（行内标红/高亮）", ""])
        for idx, d in enumerate(report["substantive_diffs"], start=1):
            dims = "、".join(d["risk_dimensions"])
            lines.extend(
                [
                    f"### {idx}. [{d['risk_level']}] {d['clause']}（{d['change_type_cn']} · {dims}）",
                    "",
                    f"- **变动要点**：{'；'.join(d['signals']) if d['signals'] else '条款内容调整'}",
                    f"- **行内对比**：{d['inline_diff']}",
                    f"- **V1 原文**：{d['old_text'] or '（无）'}",
                    f"- **V2 新文**：{d['new_text'] or '（已删除）'}",
                    "",
                ]
            )

    lines.extend(["---", "", f"> **免责声明**：{report['disclaimer']}", ""])
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="diff-contracts.py",
        description="中文合同实质差异比对工具（支持 DOCX/PDF，过滤纯格式噪音，高亮六大风险维度）",
    )
    p.add_argument("old_file", help="V1 基准合同文件路径（.docx 或 .pdf）")
    p.add_argument("new_file", help="V2 修订合同文件路径（.docx 或 .pdf）")
    p.add_argument(
        "--format",
        choices=["markdown", "json", "both"],
        default="markdown",
        help="输出格式（默认 markdown）",
    )
    p.add_argument("--output", "-o", help="Markdown（或 format=json 时的 JSON）输出路径")
    p.add_argument("--json-output", help="当 format=both 时单独保存 JSON 结果的路径")
    p.add_argument(
        "--include-noise",
        action="store_true",
        help="是否在差异列表中也展示纯空白/标点噪音项",
    )
    return p


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    old_path = Path(args.old_file)
    new_path = Path(args.new_file)
    for fp in (old_path, new_path):
        if not fp.exists():
            print(f"错误：合同文件不存在：{fp}", file=sys.stderr)
            return 2

    try:
        report = run_contract_diff(old_path, new_path, include_noise=args.include_noise)
    except RuntimeError as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 3
    except ValueError as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2

    md_text = render_diff_markdown(report)
    json_text = json.dumps(report, ensure_ascii=False, indent=2)

    if args.format == "markdown":
        if args.output:
            out = Path(args.output)
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_text(md_text, encoding="utf-8")
        else:
            print(md_text, end="")
    elif args.format == "json":
        if args.output:
            out = Path(args.output)
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_text(json_text, encoding="utf-8")
        else:
            print(json_text)
    else:  # both
        if args.output:
            out = Path(args.output)
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_text(md_text, encoding="utf-8")
        else:
            print(md_text, end="")
        if args.json_output:
            jout = Path(args.json_output)
            jout.parent.mkdir(parents=True, exist_ok=True)
            jout.write_text(json_text, encoding="utf-8")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
