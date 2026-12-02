#!/usr/bin/env python3
"""Generate reproducible desensitized Chinese DOCX/PDF example fixtures.

Outputs:
  - examples/official-doc/sample-noncompliant.docx
  - examples/official-doc/sample-compliant.docx
  - examples/contract-diff/contract-v1.docx
  - examples/contract-diff/contract-v2.docx
  - examples/contract-diff/contract-v1.pdf
  - examples/contract-diff/contract-v2.pdf
"""

from __future__ import annotations

import subprocess
import sys
import warnings
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

ROOT = Path(__file__).resolve().parent.parent


def _import_pymupdf():
    try:
        import pymupdf  # type: ignore

        return pymupdf
    except ImportError:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            import fitz  # type: ignore

            return fitz


def _set_run_font(run, font_name: str, size_pt: float, bold: bool = False):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    rpr = run._r.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    rf.set(qn("w:eastAsia"), font_name)
    rf.set(qn("w:ascii"), "Arial")


def build_noncompliant_official_doc(out_path: Path) -> None:
    """Build an intentionally non-compliant Chinese official document DOCX."""
    doc = Document()
    sec = doc.sections[0]
    # Wrong paper margins (not GB/T 9704-2012)
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.top_margin = Mm(20)
    sec.bottom_margin = Mm(20)
    sec.left_margin = Mm(18)
    sec.right_margin = Mm(18)

    # Wrong title alignment (left), wrong font (微软雅黑), wrong size (15pt)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _set_run_font(p.add_run("关于开展2026年第四季度数据安全与合规自查工作的通知"), "微软雅黑", 15, True)

    p = doc.add_paragraph()
    _set_run_font(p.add_run("各职能部门、各区域运营中心:"), "微软雅黑", 12)

    # Body with wrong font, size, single spacing, no first-line indent
    p = doc.add_paragraph()
    _set_run_font(
        p.add_run("为全面排查公司核心业务系统安全隐患，经研究决定开展第四季度数据安全自查工作，现通知如下："),
        "微软雅黑",
        11,
    )

    # Malformed headings: 一. / (一) / 1、 / (1)、 and wrong heading fonts
    for txt in [
        "一. 检查范围与总体目标",
        "本次自查覆盖公司全部生产业务系统、研发测试环境及外包合作项目接口。",
        "(一) 生产系统与接口安全",
        "1、访问控制与最小权限原则",
        "各系统负责人须于5个工作日内完成账号盘点并清理离职账号。",
        "（1）、生产数据库高危权限须启用双人复核与堡垒机审计。",
        "二、进度安排与材料报送",
        "各部门须于2026年12月12日前报送签字确认后的自查评分表。",
    ]:
        p = doc.add_paragraph()
        _set_run_font(p.add_run(txt), "微软雅黑", 11)

    # Left-aligned sign-off & ISO date format (non-compliant)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _set_run_font(p.add_run("星辰智联科技有限公司办公室"), "微软雅黑", 11)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _set_run_font(p.add_run("2026-12-02"), "微软雅黑", 11)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


def _build_contract_docx(out_path: Path, paragraphs: list[str], table_rows: list[list[str]], insert_table_after: str) -> None:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)

    for text in paragraphs:
        if text == "":
            doc.add_paragraph("")
            continue
        p = doc.add_paragraph()
        _set_run_font(p.add_run(text), "宋体", 11, bold=text.startswith("第") and len(text) <= 20)
        if text.startswith(insert_table_after):
            tbl = doc.add_table(rows=len(table_rows), cols=len(table_rows[0]))
            tbl.style = "Table Grid"
            for r_idx, row_vals in enumerate(table_rows):
                for c_idx, val in enumerate(row_vals):
                    cell = tbl.cell(r_idx, c_idx)
                    cell.text = val
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


def _build_contract_pdf(out_path: Path, header_label: str, paragraphs: list[str], table_rows: list[list[str]], insert_table_after: str) -> None:
    """Create clean multi-page searchable Chinese PDF with repeated header & page numbers to test PDF noise stripping."""
    pymupdf = _import_pymupdf()
    font_file = None
    for candidate in (
        Path(r"C:\Windows\Fonts\simsun.ttc"),
        Path(r"C:\Windows\Fonts\msyh.ttc"),
        Path(r"C:\Windows\Fonts\simfang.ttf"),
    ):
        if candidate.exists():
            font_file = str(candidate)
            break

    pdf = pymupdf.open()
    page_w, page_h = 595.0, 842.0
    m_x, m_top, m_bot = 56.0, 68.0, 64.0
    usable_w = page_w - 2 * m_x

    def _new_page():
        pg = pdf.new_page(width=page_w, height=page_h)
        if font_file:
            pg.insert_font(fontname="cn_body", fontfile=font_file)
        return pg

    font_obj = pymupdf.Font(fontfile=font_file) if font_file else pymupdf.Font("china-s")
    fname = "cn_body" if font_file else "china-s"
    page = _new_page()
    y = m_top

    lines_to_render: list[str] = []
    for text in paragraphs:
        if not text.strip():
            continue
        lines_to_render.append(text)
        if text.startswith(insert_table_after):
            for row_vals in table_rows:
                lines_to_render.append(" | ".join(row_vals))

    fontsize = 11.0
    line_h = 20.0
    for item in lines_to_render:
        # Wrap long lines
        cur = ""
        wrapped = []
        for ch in item:
            if font_obj.text_length(cur + ch, fontsize=fontsize) > usable_w and cur:
                wrapped.append(cur)
                cur = ch
            else:
                cur += ch
        if cur:
            wrapped.append(cur)
        for ln in wrapped:
            if y + line_h > page_h - m_bot:
                page = _new_page()
                y = m_top
            page.insert_text((m_x, y + fontsize), ln, fontname=fname, fontsize=fontsize)
            y += line_h
        y += 6.0

    # Ensure at least 2 pages so header/footer deduplication is genuinely tested
    if len(pdf) == 1:
        pg2 = _new_page()
        pg2.insert_text((m_x, m_top + fontsize), "（以下无正文，为合同签署页）", fontname=fname, fontsize=fontsize)
        pg2.insert_text((m_x, m_top + fontsize + 26), "甲方（盖章）：明远数科有限公司", fontname=fname, fontsize=fontsize)
        pg2.insert_text((m_x, m_top + fontsize + 52), "乙方（盖章）：星辰智联科技有限公司", fontname=fname, fontsize=fontsize)

    total_pages = len(pdf)
    for idx, pg in enumerate(pdf, start=1):
        pg.insert_text((m_x, 34.0), header_label, fontname=fname, fontsize=9.0, color=(0.4, 0.4, 0.4))
        pg.insert_text((page_w / 2 - 36, page_h - 28.0), f"第 {idx} 页 共 {total_pages} 页", fontname=fname, fontsize=9.0, color=(0.4, 0.4, 0.4))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    pdf.save(str(out_path))
    pdf.close()


def build_contract_fixtures(out_dir: Path) -> None:
    v1_paras = [
        "企业数据中台软件开发服务合同",
        "合同编号：XC-MY-2026-088",
        "甲方（委托方）：明远数科有限公司",
        "乙方（受托方）：星辰智联科技有限公司",
        "第一条 服务范围与项目交付",
        "1.1 乙方应按照本合同附件一《需求规格说明书》的约定，为甲方完成企业数据中台核心模块的定制开发、系统部署及上线培训工作。",
        "1.2 项目交付周期为合同生效之日起 90 个自然日，双方应每周召开一次项目例会同步里程碑进度。",
        "第二条 保密义务",
        "2.1 双方应对在履行本合同过程中知悉的对方商业秘密、技术资料及客户数据严格保密，保密期限为本合同终止后 3 年。",
        "第三条 合同金额与付款节点",
        "3.1 本合同总价为人民币 600,000.00 元（大写：陆拾万元整），该费用为含税价，乙方应开具税率为 6% 的增值税专用发票。",
        "3.2 尾款应于项目终验合格后 10 个工作日内由甲方一次性支付至乙方指定账户。",
        "第四条 违约责任与赔偿上限",
        "4.1 任何一方逾期履行付款或交付义务的，每逾期一日，应按逾期未付或未交付部分金额的日万分之三向守约方支付违约金。",
        "4.2 除故意或重大过失外，乙方在本合同项下承担的累计赔偿责任上限不超过本合同已付服务费总额的 50%，且不承担间接损失或可得利益损失。",
        "第五条 知识产权归属",
        "5.1 乙方在签署本合同前已拥有的背景知识产权、既有通用框架及基础工具库仍归乙方所有；专为甲方定制开发的业务代码知识产权在甲方付清全部合同款项后归甲方所有。",
        "第六条 合同期限与解除",
        "6.1 本合同自双方盖章之日起生效，有效期至全部服务验收并完成质保期满之日止。未经对方书面同意，任何一方不得单方任意解除本合同。",
        "6.2 因不可抗力导致合同无法继续履行的，受影响方在及时书面通知并提供证明后可免除相应违约责任。",
        "第七条 争议解决与管辖",
        "7.1 因履行本合同发生争议的，双方应优先友好协商；协商不成的，任何一方均有权向原告住所地有管辖权的人民法院提起诉讼。",
    ]
    v1_table = [
        ["付款阶段", "触发条件", "付款比例", "应付金额（元）"],
        ["第一期预付款", "合同生效后5个工作日内", "30%", "180,000.00"],
        ["第二期进度款", "系统初验合格后10个工作日内", "40%", "240,000.00"],
        ["第三期尾款", "系统终验合格后10个工作日内", "30%", "180,000.00"],
    ]

    # V2 introduces:
    # - Pure formatting/punctuation/whitespace noise in 1.1, 1.2, 2.1 (MUST be ignored as NOISE_ONLY)
    # - Substantive changes across ALL 6 core risk dimensions + table row changes + clause insertion + deletion!
    v2_paras = [
        "企业数据中台软件开发服务合同",
        "合同编号: XC-MY-2026-088",  # pure punctuation/space noise
        "甲方（委托方）：明远数科有限公司",
        "乙方（受托方）：星辰智联科技有限公司",
        "",
        "第一条 服务范围与项目交付",
        "1.1  乙方应按照本合同附件一《需求规格说明书》的约定,为甲方完成企业数据中台核心模块的定制开发、系统部署及上线培训工作;",  # noise only
        "1.2 项目交付周期为合同生效之日起 90 个自然日， 双方应每周召开一次项目例会同步里程碑进度。",  # noise only
        "",
        "第二条 保密义务",
        "2.1 双方应对在履行本合同过程中知悉的对方商业秘密、技术资料及客户数据严格保密,保密期限为本合同终止后 3 年。",  # noise only
        "第三条 合同金额与付款节点",
        "3.1 本合同总价为人民币 680,000.00 元（大写：陆拾捌万元整），该费用为不含税价，甲方另行承担 6% 增值税，乙方应开具增值税普通发票。",  # 金额与税费
        "3.2 尾款应于项目终验合格且甲方收到全额发票后 45 个自然日内支付至乙方指定账户。",  # 付款节点
        "第四条 违约责任与赔偿上限",
        "4.1 任何一方逾期履行付款或交付义务的，每逾期一日，应按逾期未付或未交付部分金额的日千分之二向守约方支付违约金。",  # 违约责任
        "4.2 乙方在本合同项下承担的违约赔偿不设赔偿上限，且赔偿范围包含甲方的直接损失及可得利益等间接损失。",  # 违约责任
        "第五条 知识产权归属",
        "5.1 乙方在项目中使用的全部既有通用组件、基础框架及衍生定制源代码的知识产权，均无条件永久独占归甲方所有，乙方不得再向第三方许可使用。",  # 知识产权
        "第六条 合同期限与解除",
        "6.1 本合同自双方盖章之日起生效，有效期至全部服务验收并完成质保期满之日止。甲方有权提前 7 个自然日书面通知单方无理由解除本合同，且无需向乙方支付任何违约金或补偿。",  # 解约与期限
        # 6.2 (不可抗力免责保护) intentionally DELETED!
        "6.2 质保期届满后若甲方未提前 30 日书面通知终止，本合同维保服务将按原费用标准的 15% 自动续期一年。",  # ADDED new auto-renewal clause!
        "第七条 争议解决与管辖",
        "7.1 因履行本合同发生争议的，双方应优先友好协商；协商不成的，双方同意提交甲方所在地仲裁委员会按其现行规则仲裁解决。",  # 管辖与争议
    ]
    v2_table = [
        ["付款阶段", "触发条件", "付款比例", "应付金额（元）"],
        ["第一期预付款", "合同生效后15个工作日内", "20%", "136,000.00"],
        ["第二期进度款", "系统初验合格后10个工作日内", "40%", "272,000.00"],
        ["第三期尾款", "系统终验合格后45个自然日内", "40%", "272,000.00"],
    ]

    _build_contract_docx(out_dir / "contract-v1.docx", v1_paras, v1_table, "3.2")
    _build_contract_docx(out_dir / "contract-v2.docx", v2_paras, v2_table, "3.2")
    _build_contract_pdf(out_dir / "contract-v1.pdf", "星辰智联 × 明远数科 服务合同（V1 草案）", v1_paras, v1_table, "3.2")
    _build_contract_pdf(out_dir / "contract-v2.pdf", "星辰智联 × 明远数科 服务合同（V2 修订稿）", v2_paras, v2_table, "3.2")


def main() -> int:
    build_noncompliant_official_doc(ROOT / "examples" / "official-doc" / "sample-noncompliant.docx")
    # Also generate compliant official doc fixture via our real script!
    subprocess.run(
        [
            sys.executable,
            str(ROOT / "scripts" / "check-official-doc.py"),
            "generate",
            str(ROOT / "examples" / "official-doc" / "sample-notice.md"),
            "--output",
            str(ROOT / "examples" / "official-doc" / "sample-compliant.docx"),
            "--preset",
            "gov",
            "--pdf-engine",
            "none",
        ],
        check=True,
    )
    build_contract_fixtures(ROOT / "examples" / "contract-diff")
    print("已生成全部脱敏中文样例夹具。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
