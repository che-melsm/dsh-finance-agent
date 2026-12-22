"""Smoke test: fictional statements -> analyzer -> summary."""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ANALYZER = ROOT / "skills" / "income-expense-analyst" / "scripts" / "finance_analyzer.py"
GENERATOR = ROOT / "examples" / "generate_mock_data.py"


class MockPipelineTest(unittest.TestCase):
    def test_generate_and_analyze(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            subprocess.run([sys.executable, str(GENERATOR), "--out-dir", str(tmp_path / "mock")], check=True)
            subprocess.run(
                [
                    sys.executable, str(ANALYZER),
                    "--wechat", str(tmp_path / "mock" / "wechat_mock.xlsx"),
                    "--alipay", str(tmp_path / "mock" / "alipay_mock.csv"),
                    "--skip-bank",
                    "--out-dir", str(tmp_path / "analysis"),
                ],
                check=True,
            )
            out = tmp_path / "analysis"
            for name in ("ledger.xlsx", "summary.json", "transactions.csv", "build_notes.md"):
                self.assertTrue((out / name).is_file(), name)
            summary = json.loads((out / "summary.json").read_text(encoding="utf-8"))
            h = summary["headline"]
            self.assertAlmostEqual(h["external_income"], 78786.00, places=2)
            self.assertAlmostEqual(h["external_expense"], 34339.00, places=2)
            self.assertAlmostEqual(h["net_surplus"], 44447.00, places=2)
            self.assertEqual(h["record_count"], 150)
            self.assertEqual(len(summary["monthly"]), 12)
            self.assertGreater(len(summary["expense_categories"]), 0)
            self.assertTrue(summary["reconciliation"]["balance_check"]["ok"])


if __name__ == "__main__":
    unittest.main()
