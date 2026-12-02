#!/usr/bin/env python3
"""End-to-end automated acceptance test suite for CN Office Flows."""

from __future__ import annotations

import csv
import json
import subprocess
import sys
import tempfile
import unittest
import warnings
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "scripts"
EXAMPLES = ROOT / "examples"


def _import_pymupdf():
    try:
        import pymupdf  # type: ignore

        return pymupdf
    except ImportError:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            import fitz  # type: ignore

            return fitz


def run_script(script_name: str, args: list[str], expect_rc: int | None = 0) -> subprocess.CompletedProcess:
    cmd = [sys.executable, str(SCRIPTS / script_name), *args]
    res = subprocess.run(cmd, cwd=str(ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace")
    if expect_rc is not None and res.returncode != expect_rc:
        raise AssertionError(
            f"命令退出码异常（期望 {expect_rc}，实际 {res.returncode}）：{' '.join(cmd)}\n"
            f"STDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}"
        )
    return res


class TestPluginValidation(unittest.TestCase):
    def test_strict_offline_validation_zero_errors_zero_warnings(self):
        res = run_script("validate-plugin.py", ["--strict", "."], expect_rc=0)
        self.assertIn("警告 0 项", res.stdout)
        self.assertIn("错误 0 项", res.stdout)


class TestOfficialDocWorkflow(unittest.TestCase):
    def test_generate_check_and_pdf_export(self):
        with tempfile.TemporaryDirectory(prefix="cn_doc_test_") as td:
            out_docx = Path(td) / "notice.docx"
            out_pdf_auto = Path(td) / "notice-auto.pdf"
            out_pdf_fitz = Path(td) / "notice-fitz.pdf"
            report_json = Path(td) / "report.json"

            # 1) Generate compliant DOCX + PDF (auto engine)
            res = run_script(
                "check-official-doc.py",
                [
                    "generate",
                    str(EXAMPLES / "official-doc" / "sample-notice.md"),
                    "--output",
                    str(out_docx),
                    "--pdf",
                    str(out_pdf_auto),
                    "--pdf-engine",
                    "auto",
                    "--preset",
                    "gov",
                    "--format",
                    "json",
                    "--report",
                    str(report_json),
                ],
                expect_rc=0,
            )
            self.assertTrue(out_docx.exists())
            self.assertTrue(out_pdf_auto.exists() and out_pdf_auto.stat().st_size > 1000)

            rep = json.loads(report_json.read_text(encoding="utf-8"))
            self.assertTrue(rep["summary"]["passed"], f"Generated doc failed checks: {rep}")
            self.assertEqual(rep["summary"]["fail"], 0)
            self.assertGreaterEqual(rep["summary"]["pass"], 8)
            self.assertIn(rep["pdf_export"]["engine"], ("libreoffice", "word", "pymupdf"))

            # 2) Verify PDF check passes too
            pdf_chk = run_script(
                "check-official-doc.py",
                ["check", str(out_pdf_auto), "--preset", "gov", "--format", "json"],
                expect_rc=0,
            )
            pdf_rep = json.loads(pdf_chk.stdout)
            self.assertTrue(pdf_rep["summary"]["passed"], f"Generated PDF failed check: {pdf_rep}")

            # 3) Explicitly verify PyMuPDF pure-Python fallback renderer
            run_script(
                "check-official-doc.py",
                [
                    "generate",
                    str(EXAMPLES / "official-doc" / "sample-notice.md"),
                    "--output",
                    str(Path(td) / "notice2.docx"),
                    "--pdf",
                    str(out_pdf_fitz),
                    "--pdf-engine",
                    "pymupdf",
                    "--preset",
                    "gov",
                ],
                expect_rc=0,
            )
            self.assertTrue(out_pdf_fitz.exists() and out_pdf_fitz.stat().st_size > 1000)

    def test_noncompliant_check_and_autofix(self):
        noncomp = EXAMPLES / "official-doc" / "sample-noncompliant.docx"
        self.assertTrue(noncomp.exists(), "缺少 sample-noncompliant.docx，请先运行 examples/generate_fixtures.py")

        # 1) Check non-compliant doc -> must fail and catch multiple concrete errors
        chk = run_script(
            "check-official-doc.py",
            ["check", str(noncomp), "--preset", "gov", "--format", "json"],
            expect_rc=1,
        )
        rep = json.loads(chk.stdout)
        self.assertFalse(rep["summary"]["passed"])
        self.assertGreaterEqual(rep["summary"]["fail"], 5)
        failed_items = {c["item"] for c in rep["checks"] if c["status"] == "FAIL"}
        for expected in ("页边距设置", "主标题格式", "正文字体与字号", "正文行距与首行缩进", "标题序号与层级字体", "落款与成文日期"):
            self.assertIn(expected, failed_items)

        # 2) Fix non-compliant doc -> must pass 100% with 0 FAIL
        with tempfile.TemporaryDirectory(prefix="cn_doc_fix_") as td:
            fixed_docx = Path(td) / "fixed.docx"
            fix_res = run_script(
                "check-official-doc.py",
                [
                    "fix",
                    str(noncomp),
                    "--output",
                    str(fixed_docx),
                    "--preset",
                    "gov",
                    "--format",
                    "json",
                ],
                expect_rc=0,
            )
            fix_rep = json.loads(fix_res.stdout)
            self.assertTrue(fix_rep["summary"]["passed"], f"Auto-fixed doc still failed: {fix_rep}")
            self.assertEqual(fix_rep["summary"]["fail"], 0)

    def test_soe_preset_and_custom_profile(self):
        with tempfile.TemporaryDirectory(prefix="cn_doc_soe_") as td:
            custom_prof = Path(td) / "custom.json"
            custom_prof.write_text(
                json.dumps({"margins_mm": {"top": 30.0, "bottom": 30.0}}),
                encoding="utf-8",
            )
            out_docx = Path(td) / "soe.docx"
            res = run_script(
                "check-official-doc.py",
                [
                    "generate",
                    str(EXAMPLES / "official-doc" / "sample-notice.md"),
                    "--output",
                    str(out_docx),
                    "--preset",
                    "soe",
                    "--profile",
                    str(custom_prof),
                    "--format",
                    "json",
                ],
                expect_rc=0,
            )
            rep = json.loads(res.stdout)
            self.assertTrue(rep["summary"]["passed"])
            self.assertIn("自定义覆盖", rep["preset"])


class TestContractDiffWorkflow(unittest.TestCase):
    EXPECTED_DIMENSIONS = {
        "金额与税费",
        "付款节点",
        "违约责任",
        "知识产权",
        "管辖与争议",
        "解约与期限",
    }

    def test_docx_vs_docx_zero_omission_and_noise_filter(self):
        v1 = EXAMPLES / "contract-diff" / "contract-v1.docx"
        v2 = EXAMPLES / "contract-diff" / "contract-v2.docx"
        with tempfile.TemporaryDirectory(prefix="cn_diff_") as td:
            md_out = Path(td) / "diff.md"
            json_out = Path(td) / "diff.json"
            run_script(
                "diff-contracts.py",
                [str(v1), str(v2), "--format", "both", "--output", str(md_out), "--json-output", str(json_out)],
                expect_rc=0,
            )
            md_txt = md_out.read_text(encoding="utf-8")
            rep = json.loads(json_out.read_text(encoding="utf-8"))

            # Mandatory disclaimer check
            self.assertIn("仅供参考、不构成正式法律意见", md_txt)
            self.assertIn("仅供参考、不构成正式法律意见", rep["disclaimer"])

            # Noise filtering check (planted 1.1, 1.2, 2.1, contract_no formatting tweaks)
            self.assertGreaterEqual(rep["summary"]["noise_only_count"], 3)

            # All 6 core legal/commercial dimensions hit with zero omission
            hit_dims = set(rep["summary"]["hit_dimensions"].keys())
            self.assertTrue(
                self.EXPECTED_DIMENSIONS.issubset(hit_dims),
                f"遗漏核心风险维度：{self.EXPECTED_DIMENSIONS - hit_dims}",
            )

            # Verify table changes, clause deletion (不可抗力), and clause addition (自动续期) are all caught
            all_diff_text = "\n".join(
                d["clause"] + " " + d["old_text"] + " " + d["new_text"] for d in rep["substantive_diffs"]
            )
            self.assertIn("表格", all_diff_text, "未捕获合同付款节点表格中的实质改动")
            self.assertIn("680,000.00", all_diff_text)
            self.assertIn("45 个自然日", all_diff_text)
            self.assertIn("日千分之二", all_diff_text)
            self.assertIn("仲裁委员会", all_diff_text)
            self.assertIn("不可抗力", all_diff_text, "未捕获被删除的不可抗力条款")
            self.assertIn("自动续期", all_diff_text, "未捕获新增的自动续期条款")
            self.assertGreaterEqual(rep["summary"]["deleted_count"], 1)
            self.assertGreaterEqual(rep["summary"]["added_count"], 1)

    def test_pdf_vs_pdf_and_cross_format(self):
        v1_pdf = EXAMPLES / "contract-diff" / "contract-v1.pdf"
        v2_pdf = EXAMPLES / "contract-diff" / "contract-v2.pdf"
        res = run_script("diff-contracts.py", [str(v1_pdf), str(v2_pdf), "--format", "json"], expect_rc=0)
        rep = json.loads(res.stdout)
        hit_dims = set(rep["summary"]["hit_dimensions"].keys())
        self.assertTrue(
            self.EXPECTED_DIMENSIONS.issubset(hit_dims),
            f"PDF 比对遗漏风险维度：{self.EXPECTED_DIMENSIONS - hit_dims}",
        )
        # Ensure repeated PDF page numbers didn't leak as substantive diffs
        for d in rep["substantive_diffs"]:
            self.assertNotRegex(d["new_text"], r"^第\s*\d+\s*页")

        # Cross-format DOCX vs PDF
        v1_docx = EXAMPLES / "contract-diff" / "contract-v1.docx"
        cross = run_script("diff-contracts.py", [str(v1_docx), str(v2_pdf), "--format", "json"], expect_rc=0)
        cross_rep = json.loads(cross.stdout)
        self.assertGreaterEqual(cross_rep["summary"]["high_risk_count"], 6)

    def test_scanned_image_pdf_triggers_ocr_guidance(self):
        pymupdf = _import_pymupdf()
        with tempfile.TemporaryDirectory(prefix="cn_scan_") as td:
            scan_pdf = Path(td) / "scanned.pdf"
            doc = pymupdf.open()
            doc.new_page(width=595, height=842)  # Blank / image-only page with 0 text
            doc.save(str(scan_pdf))
            doc.close()

            res = run_script(
                "diff-contracts.py",
                [str(scan_pdf), str(EXAMPLES / "contract-diff" / "contract-v2.pdf")],
                expect_rc=3,
            )
            self.assertIn("OCR", res.stderr)


class TestWeeklyExpenseWorkflow(unittest.TestCase):
    def _assert_workbook_valid(self, xlsx_path: Path, summary_path: Path, expected_count: int = 7):
        summary = json.loads(summary_path.read_text(encoding="utf-8"))
        self.assertEqual(summary["item_count"], expected_count)
        self.assertAlmostEqual(summary["total_amount"], 1980.00, places=2)
        self.assertEqual(summary["rmb_uppercase"], "壹仟玖佰捌拾元整")
        self.assertEqual(summary["duplicate_invoices"], ["24312000000881234501"])

        wb = openpyxl.load_workbook(str(xlsx_path), data_only=False)
        self.assertEqual(wb.sheetnames, ["报销汇总", "报销明细"])

        # Sheet 1: 报销汇总 formula & structure assertions
        ws_sum = wb["报销汇总"]
        sum_formulas = [
            str(cell.value)
            for row in ws_sum.iter_rows()
            for cell in row
            if isinstance(cell.value, str) and cell.value.startswith("=")
        ]
        self.assertTrue(any("COUNTIF(" in f for f in sum_formulas), "报销汇总缺少 COUNTIF 公式")
        self.assertTrue(any("SUMIF(" in f for f in sum_formulas), "报销汇总缺少 SUMIF 分类小计公式")
        self.assertTrue(any("SUM(" in f for f in sum_formulas), "报销汇总缺少 SUM 总计公式")
        self.assertIn("重复发票号", str(ws_sum["B5"].value))

        # Sheet 2: 报销明细 flat header, text invoice format, formulas, duplicate alert
        ws_det = wb["报销明细"]
        self.assertEqual(len(ws_det.merged_cells.ranges), 0, "报销明细页不应存在合并单元格以利财务导入")
        self.assertEqual(ws_det["A1"].value, "序号")
        self.assertEqual(ws_det["E2"].number_format, "@")
        self.assertEqual(ws_det["E2"].value, "24312000000881234501")

        # Bottom total row formulas
        total_row = expected_count + 2
        self.assertEqual(ws_det.cell(row=total_row, column=1).value, "合计")
        self.assertEqual(ws_det.cell(row=total_row, column=7).value, f"=SUM(G2:G{expected_count + 1})")
        self.assertEqual(ws_det.cell(row=total_row, column=8).value, f"=SUM(H2:H{expected_count + 1})")
        self.assertEqual(ws_det.cell(row=total_row, column=9).value, f"=SUM(I2:I{expected_count + 1})")

        # Duplicate invoice rows flagged & highlighted
        dup_flagged = 0
        for r in range(2, expected_count + 2):
            note_val = str(ws_det.cell(row=r, column=11).value or "")
            if "重复发票号" in note_val:
                dup_flagged += 1
                self.assertEqual(ws_det.cell(row=r, column=5).fill.fgColor.rgb[-6:], "FFF3CD")
        self.assertEqual(dup_flagged, 2)

    def test_json_csv_and_raw_text_inputs(self):
        with tempfile.TemporaryDirectory(prefix="cn_exp_") as td:
            td_p = Path(td)

            # 1) JSON input + flat CSV export
            xlsx_json = td_p / "from-json.xlsx"
            csv_export = td_p / "flat-export.csv"
            sum_json = td_p / "sum-json.json"
            run_script(
                "build-expense-xlsx.py",
                [
                    "--input",
                    str(EXAMPLES / "weekly-expense" / "sample-expenses.json"),
                    "--output",
                    str(xlsx_json),
                    "--export-csv",
                    str(csv_export),
                    "--summary-json",
                    str(sum_json),
                ],
                expect_rc=0,
            )
            self._assert_workbook_valid(xlsx_json, sum_json)
            with csv_export.open("r", encoding="utf-8-sig") as fh:
                rows = list(csv.reader(fh))
            self.assertEqual(len(rows), 8)  # 1 header + 7 detail rows, no total row

            # 2) CSV input
            xlsx_csv = td_p / "from-csv.xlsx"
            sum_csv = td_p / "sum-csv.json"
            run_script(
                "build-expense-xlsx.py",
                [
                    "--input",
                    str(EXAMPLES / "weekly-expense" / "sample-expenses.csv"),
                    "--output",
                    str(xlsx_csv),
                    "--summary-json",
                    str(sum_csv),
                ],
                expect_rc=0,
            )
            self._assert_workbook_valid(xlsx_csv, sum_csv)

            # 3) Raw mixed Chinese worklog + invoice text input
            xlsx_txt = td_p / "from-raw-text.xlsx"
            sum_txt = td_p / "sum-txt.json"
            run_script(
                "build-expense-xlsx.py",
                [
                    "--input",
                    str(EXAMPLES / "weekly-expense" / "raw-worklog-and-invoices.txt"),
                    "--output",
                    str(xlsx_txt),
                    "--summary-json",
                    str(sum_txt),
                ],
                expect_rc=0,
            )
            self._assert_workbook_valid(xlsx_txt, sum_txt)


if __name__ == "__main__":
    suite = unittest.defaultTestLoader.loadTestsFromModule(sys.modules[__name__])
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)
    raise SystemExit(0 if result.wasSuccessful() else 1)
