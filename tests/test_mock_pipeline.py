"""Synthetic pipeline regression tests: fictional statements -> analyzer -> reports."""
from __future__ import annotations

import csv
import json
import os
import re
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ANALYZER = ROOT / "skills" / "income-expense-analyst" / "scripts" / "finance_analyzer.py"
RENDERER = ROOT / "skills" / "income-expense-analyst" / "assets" / "render_report.py"
GENERATOR = ROOT / "examples" / "generate_mock_data.py"
DEMO = ROOT / "examples" / "demo_output"
DRIVE_PATH = re.compile(r"[A-Za-z]:[\\/]")


class MockPipelineTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._temp = tempfile.TemporaryDirectory(prefix="finance_pipeline_")
        cls.tmp = Path(cls._temp.name)
        cls.mock_dir = cls.tmp / "mock"
        cls.analysis_dir = cls.tmp / "analysis"
        cls.report_dir = cls.tmp / "report"
        cls.env = os.environ.copy()
        cls.env["PYTHONUTF8"] = "1"
        cls.env["PYTHONIOENCODING"] = "utf-8"
        cls.run_python([str(GENERATOR), "--out-dir", str(cls.mock_dir)])
        cls.run_python(
            [
                str(ANALYZER),
                "--wechat", str(cls.mock_dir / "wechat_mock.xlsx"),
                "--alipay", str(cls.mock_dir / "alipay_mock.csv"),
                "--skip-bank",
                "--demo",
                "--out-dir", str(cls.analysis_dir),
            ]
        )
        # The summary flag written by the analyzer must be enough to label the report;
        # renderer --demo is tested separately below.
        cls.run_python(
            [
                str(RENDERER),
                "--summary", str(cls.analysis_dir / "summary.json"),
                "--out-dir", str(cls.report_dir),
            ]
        )
        cls.summary = json.loads((cls.analysis_dir / "summary.json").read_text(encoding="utf-8"))
        cls.md = (cls.report_dir / "收支分析报告_2025.md").read_text(encoding="utf-8")
        cls.html = (cls.report_dir / "收支分析报告_2025.html").read_text(encoding="utf-8")

    @classmethod
    def tearDownClass(cls) -> None:
        cls._temp.cleanup()

    @staticmethod
    def run_python(args: list[str], *, check: bool = True) -> subprocess.CompletedProcess[str]:
        cls = MockPipelineTest
        return subprocess.run(
            [sys.executable, *args],
            cwd=ROOT,
            env=cls.env,
            text=True,
            encoding="utf-8",
            capture_output=True,
            check=check,
            timeout=120,
        )

    def render_variant(self, name: str, summary: dict, *extra: str) -> tuple[str, str]:
        case_dir = self.tmp / name
        summary_path = case_dir / "plain_summary.json"
        case_dir.mkdir(parents=True, exist_ok=True)
        summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
        result = self.run_python(
            [str(RENDERER), "--summary", str(summary_path), "--out-dir", str(case_dir / "report"), *extra]
        )
        self.assertEqual(result.returncode, 0)
        md = (case_dir / "report" / "收支分析报告_2025.md").read_text(encoding="utf-8")
        html = (case_dir / "report" / "收支分析报告_2025.html").read_text(encoding="utf-8")
        return md, html

    def test_generate_and_analyze_numbers_and_counts(self) -> None:
        for name in ("ledger.xlsx", "summary.json", "transactions.csv", "build_notes.md"):
            self.assertTrue((self.analysis_dir / name).is_file(), name)
        h = self.summary["headline"]
        self.assertAlmostEqual(h["external_income"], 78786.00, places=2)
        self.assertAlmostEqual(h["external_expense"], 34339.00, places=2)
        self.assertAlmostEqual(h["net_surplus"], 44447.00, places=2)
        self.assertAlmostEqual(h["savings_rate"], 56.41, places=2)
        self.assertEqual(h["record_count"], 150)
        self.assertEqual(h["income_row_count"], 27)
        self.assertEqual(h["expense_row_count"], 121)
        self.assertEqual(h["refund_row_count"], 2)
        self.assertEqual(len(self.summary["monthly"]), 12)
        self.assertEqual(len(self.summary["income_categories"]), 4)
        self.assertEqual(len(self.summary["expense_categories"]), 11)
        self.assertEqual(self.summary["meta"]["profile"]["name"], "用户")
        self.assertNotIn("_bank_raw", self.summary)

        with (self.analysis_dir / "transactions.csv").open(encoding="utf-8-sig", newline="") as fh:
            rows = list(csv.DictReader(fh))
        self.assertEqual(len(rows), 163)
        included = [row for row in rows if row["include"] == "True"]
        self.assertEqual(len(included), 150)
        self.assertEqual(sum(row["flow"] == "收入" for row in included), 27)
        self.assertEqual(sum(row["flow"] == "支出" for row in included), 121)
        self.assertEqual(sum(row["flow"] == "退款" for row in included), 2)
        outside = [row for row in rows if row["include"] != "True"]
        self.assertEqual(len(outside), 13)
        self.assertEqual(sum(row["is_internal"] == "True" for row in outside), 12)

    def test_synthetic_flag_and_not_applicable_bank_check(self) -> None:
        self.assertIs(self.summary["meta"]["is_mock"], True)
        self.assertEqual([s["id"] for s in self.summary["meta"]["sources"]], ["wechat", "alipay"])
        self.assertEqual(self.summary["meta"]["period"]["bank_end"], "")
        rec = self.summary["reconciliation"]
        self.assertEqual(rec["bank_rows"], 0)
        self.assertEqual(rec["balance_check"]["status"], "not_applicable")
        self.assertIsNone(rec["balance_check"]["ok"])
        self.assertIn("未提供银行流水", rec["balance_check"]["detail"])
        self.assertIn("未执行", rec["balance_check"]["detail"])
        bank_quality = next(q for q in self.summary["quality"] if q["issue"] == "未包含银行流水")
        self.assertIn("未执行", bank_quality["impact"])
        notes = (self.analysis_dir / "build_notes.md").read_text(encoding="utf-8")
        self.assertIn("MOCK 示例数据", notes)
        self.assertIn(rec["balance_check"]["detail"], notes)
        self.assertNotIn("三源闭环校验通过", notes)

    def test_reports_show_mock_neutral_bank_status_and_portable_paths(self) -> None:
        self.assertIn("MOCK 示例数据", self.md)
        self.assertIn('class="mock-banner"', self.html)
        self.assertIn('<div class="mock-banner" role="alert"><span>MOCK 示例数据</span>', self.html)
        for text in (self.md, self.html):
            self.assertIn("银行对账未执行", text)
            self.assertIn("未提供银行流水", text)
            self.assertIn("未执行", text)
            self.assertIn("平台账单核对与去重", text)
            self.assertNotIn("三源", text)
            self.assertNotIn("闭环校验通过", text)
            self.assertNotIn("所有银行流水均已匹配", text)
            self.assertNotIn("用**", text)
            self.assertNotIn("已提供的三源账单", text)
            self.assertIsNone(DRIVE_PATH.search(text), "report contains a drive-letter path")
            self.assertNotIn(str(ROOT), text)
            self.assertNotIn(str(self.tmp), text)
            self.assertIn("skills/income-expense-analyst/assets/render_report.py", text)
        self.assertIn("recon-card neutral", self.html)
        self.assertNotIn("recon-card ok", self.html)
        self.assertNotIn('<div class="callout callout-ok">', self.html)
        self.assertIn("双源账单合并", self.html)
        self.assertIn("账户：用户", self.md)
        self.assertIn("| 银行流水对账 | — | — | 未提供银行流水；银行对账（余额连续性校验）未执行 |", self.md)

    def test_explicit_renderer_demo_flag_and_unmarked_summary(self) -> None:
        plain = json.loads(json.dumps(self.summary))
        plain["meta"].pop("is_mock", None)
        md_plain, html_plain = self.render_variant("unmarked", plain)
        self.assertNotIn("MOCK 示例数据", md_plain)
        self.assertNotIn('class="mock-banner"', html_plain)
        self.assertIn("银行对账未执行", md_plain)

        md_forced, html_forced = self.render_variant("forced-demo", plain, "--demo")
        self.assertIn("MOCK 示例数据", md_forced)
        self.assertIn('class="mock-banner"', html_forced)
        self.assertIn("--demo", md_forced)

    def test_legacy_vacuous_bank_success_is_downgraded(self) -> None:
        legacy = json.loads(json.dumps(self.summary))
        legacy["meta"].pop("is_mock", None)
        legacy["reconciliation"]["bank_rows"] = 0
        legacy["reconciliation"]["balance_check"] = {
            "ok": True,
            "detail": "银行流水 0 行；余额连续性未通过 0 行。",
        }
        md, html = self.render_variant("legacy", legacy)
        self.assertNotIn("三源", md)
        self.assertNotIn("三源", html)
        self.assertNotIn("recon-card ok", html)
        self.assertIn("recon-card neutral", html)
        self.assertIn("银行对账未执行", md)
        self.assertIn("银行对账未执行", html)
        self.assertNotIn("余额连续性未通过 0 行", md)
        self.assertNotIn("余额连续性未通过 0 行", html)

    def test_zero_record_bank_source_does_not_count_as_a_source(self) -> None:
        empty_bank = json.loads(json.dumps(self.summary))
        empty_bank["meta"].pop("is_mock", None)
        empty_bank["meta"]["sources"].append(
            {"id": "boc", "name": "中国银行借记卡", "file": "", "records": 0, "debit": 0.0, "credit": 0.0}
        )
        empty_bank["reconciliation"]["bank_rows"] = 0
        empty_bank["reconciliation"]["balance_check"] = {"ok": True, "detail": "银行流水 0 行；余额连续性未通过 0 行。"}
        md, html = self.render_variant("empty-bank-source", empty_bank)
        for text in (md, html):
            self.assertNotIn("三源", text)
            self.assertNotIn("闭环校验通过", text)
            self.assertNotIn("中国银行借记卡", text)
            self.assertIn("银行对账未执行", text)
        self.assertIn("本次分析合并 **2 个来源**", md)
        self.assertIn("recon-card neutral", html)
        self.assertNotIn("recon-card ok", html)

    def test_bank_coverage_still_uses_three_source_labels(self) -> None:
        bank = json.loads(json.dumps(self.summary))
        bank["meta"]["is_mock"] = False
        bank["meta"]["sources"].append(
            {
                "id": "boc",
                "name": "中国银行借记卡",
                "file": "bank_fixture.pdf",
                "records": 5,
                "debit": 100.0,
                "credit": 200.0,
            }
        )
        bank["reconciliation"]["bank_rows"] = 5
        bank["reconciliation"]["bank_debit"] = 100.0
        bank["reconciliation"]["bank_credit"] = 200.0
        bank["reconciliation"]["balance_check"] = {
            "status": "passed",
            "ok": True,
            "detail": "银行流水 5 行；余额连续性未通过 0 行。",
        }
        bank["headline"]["bank_net_change"] = 100.0
        md, html = self.render_variant("bank-covered", bank)
        self.assertIn("三源闭环校验通过", md)
        self.assertIn("## 五、三源对账与去重", md)
        self.assertIn("recon-card ok", html)
        self.assertNotIn("MOCK 示例数据", md)
        self.assertNotIn('class="mock-banner"', html)

    def test_single_bank_row_cannot_prove_balance_continuity(self) -> None:
        bank = self.tmp / "one_row.json"
        bank.write_text(json.dumps([{
            "date": "2025-01-05", "time": "10:00:00",
            "amount": 100, "balance": 1100, "name": "结息",
        }]), encoding="utf-8")
        out = self.tmp / "single_analysis"
        self.run_python([
            str(ANALYZER), "--wechat", str(self.mock_dir / "wechat_mock.xlsx"),
            "--alipay", str(self.mock_dir / "alipay_mock.csv"),
            "--bank-json", str(bank), "--out-dir", str(out), "--demo",
        ])
        summary = json.loads((out / "summary.json").read_text(encoding="utf-8"))
        rec = summary["reconciliation"]
        self.assertEqual(rec["bank_rows"], 1)
        self.assertEqual(rec["bank_credit"], 100)
        self.assertEqual(rec["balance_check"]["status"], "not_applicable")
        self.assertIsNone(rec["balance_check"]["ok"])
        notes = (out / "build_notes.md").read_text(encoding="utf-8")
        self.assertIn("仅 1 行", notes)
        self.assertIn("银行记录 1 条", notes)
        for case in ("single", "legacy-single"):
            if case == "legacy-single":
                rec["balance_check"] = {"ok": True, "status": "passed", "detail": "校验通过"}
            for text in self.render_variant(case, summary):
                self.assertIn("仅 1 行", text)
                self.assertIn("银行对账未执行", text)
                self.assertNotIn("闭环校验通过", text)
                self.assertNotIn("未提供银行流水", text)

    def test_real_bank_rows_produce_passed_status(self) -> None:
        bank_rows = [
            {
                "date": "2025-01-05", "time": "10:00:00", "amount": 100.00, "balance": 1100.00,
                "name": "结息", "counterparty": "示例银行", "memo": "活期利息",
            },
            {
                "date": "2025-01-06", "time": "10:00:00", "amount": -100.00, "balance": 1000.00,
                "name": "网上快捷支付", "counterparty": "示例商户", "memo": "线下消费",
            },
        ]
        bank_json = self.tmp / "bank_fixture.json"
        bank_json.write_text(json.dumps(bank_rows, ensure_ascii=False), encoding="utf-8")
        out = self.tmp / "bank_analysis"
        self.run_python(
            [
                str(ANALYZER),
                "--wechat", str(self.mock_dir / "wechat_mock.xlsx"),
                "--alipay", str(self.mock_dir / "alipay_mock.csv"),
                "--bank-json", str(bank_json),
                "--out-dir", str(out),
            ]
        )
        summary = json.loads((out / "summary.json").read_text(encoding="utf-8"))
        self.assertIs(summary["meta"]["is_mock"], False)
        self.assertEqual(summary["reconciliation"]["bank_rows"], 2)
        self.assertEqual(summary["reconciliation"]["balance_check"]["status"], "passed")
        self.assertIs(summary["reconciliation"]["balance_check"]["ok"], True)
        self.assertIn("银行流水 2 行", summary["reconciliation"]["balance_check"]["detail"])
        self.assertEqual(summary["meta"]["period"]["bank_end"], "2025-01-06")

    def test_committed_demo_artifacts_are_self_identifying_and_portable(self) -> None:
        committed = json.loads((DEMO / "analysis" / "summary.json").read_text(encoding="utf-8"))
        self.assertIs(committed["meta"]["is_mock"], True)
        self.assertEqual(committed["reconciliation"]["balance_check"]["status"], "not_applicable")
        self.assertIsNone(committed["reconciliation"]["balance_check"]["ok"])
        for rel in (
            Path("analysis") / "build_notes.md",
            Path("report") / "收支分析报告_2025.md",
            Path("report") / "收支分析报告_2025.html",
        ):
            text = (DEMO / rel).read_text(encoding="utf-8")
            self.assertIn("MOCK 示例数据", text)
            self.assertNotIn("三源", text)
            self.assertNotIn("闭环校验通过", text)
            self.assertIsNone(DRIVE_PATH.search(text), rel)
        committed_md = (DEMO / "report" / "收支分析报告_2025.md").read_text(encoding="utf-8")
        committed_html = (DEMO / "report" / "收支分析报告_2025.html").read_text(encoding="utf-8")
        self.assertIn("recon-card neutral", committed_html)
        self.assertNotIn("recon-card ok", committed_html)
        for text in (committed_md, committed_html):
            self.assertIn(
                "skills/income-expense-analyst/assets/render_report.py --summary examples/demo_output/analysis/summary.json "
                "--out-dir examples/demo_output/report",
                text,
            )
            self.assertNotIn("_finance_tmp", text)
        self.assertIn("--demo", committed_md)
        self.assertIn("--demo", committed_html)


def load_tests(loader: unittest.TestLoader, tests: unittest.TestSuite, pattern: str | None) -> unittest.TestSuite:
    return loader.loadTestsFromTestCase(MockPipelineTest)


if __name__ == "__main__":
    unittest.main()
