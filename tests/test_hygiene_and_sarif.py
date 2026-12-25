"""Tests for xlaudit-inspired hygiene checks and SARIF 2.1.0 export."""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from openpyxl import Workbook

from hygiene_check import check_workbook_hygiene, result_to_sarif

ROOT = Path(__file__).resolve().parents[1]


class HygieneAndSarifTests(unittest.TestCase):
    def test_detects_hidden_sheets_volatile_formulas_and_external_links(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "sample.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "Main"
            ws["A1"] = "=TODAY()"
            ws["A2"] = "=NOW()+1"
            ws["A3"] = '="TODAY()"'  # string literal only — must NOT count
            ws["A4"] = "=SUM(B1:B2)"
            ws["A5"] = "=[1]Sheet1!A1"
            hidden = wb.create_sheet("HiddenData")
            hidden.sheet_state = "hidden"
            very_hidden = wb.create_sheet("Secret")
            very_hidden.sheet_state = "veryHidden"
            wb.save(path)

            # Inject a synthetic externalLink XML part into the OOXML zip.
            with zipfile.ZipFile(path, "a") as zf:
                zf.writestr("xl/externalLinks/externalLink1.xml", "<externalLink/>")

            hygiene = check_workbook_hygiene(path)
            self.assertEqual(hygiene["externalLinks"]["count"], 1)
            self.assertEqual(len(hygiene["externalLinks"]["formulaSamples"]), 1)
            self.assertEqual(hygiene["hiddenSheets"]["count"], 2)
            self.assertEqual(
                [s["state"] for s in hygiene["hiddenSheets"]["sheets"]],
                ["hidden", "veryHidden"],
            )
            self.assertEqual(hygiene["volatileFormulas"]["count"], 2)
            self.assertEqual(
                [s["function"] for s in hygiene["volatileFormulas"]["samples"]],
                ["TODAY", "NOW"],
            )

    def test_detects_circular_refs_and_hardcoded_formula_column_override(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "cycles_and_hc.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "Calc"
            # 2-node cycle: A1 -> B1 -> A1 and self-ref C1 -> C1
            ws["A1"] = "=B1+1"
            ws["B1"] = "=A1+1"
            ws["C1"] = "=C1*2"
            # String literal mentioning own coordinate must NOT count as a cycle
            ws["D1"] = '="D1"'
            # Formula column E with 4 formulas sandwiching hardcoded constant 999 at E4
            ws["E1"] = 10  # top input — must NOT be flagged
            ws["E2"] = "=A1*2"
            ws["E3"] = "=A1*3"
            ws["E4"] = 999  # hardcoded override inside formula block!
            ws["E5"] = "=A1*5"
            ws["E6"] = "=A1*6"
            ws["E7"] = 100  # bottom total/override outside sandwich — must NOT be flagged
            wb.save(path)

            hygiene = check_workbook_hygiene(path)
            self.assertEqual(hygiene["circularReferences"]["count"], 2)
            cycles = [item["cycle"] for item in hygiene["circularReferences"]["samples"]]
            self.assertTrue(any(c == ["A1", "B1", "A1"] or c == ["B1", "A1", "B1"] for c in cycles))
            self.assertTrue(any(c == ["C1", "C1"] for c in cycles))
            self.assertEqual(hygiene["hardcodedInFormulaColumns"]["count"], 1)
            self.assertEqual(hygiene["hardcodedInFormulaColumns"]["samples"][0]["cell"], "E4")
            self.assertEqual(hygiene["hardcodedInFormulaColumns"]["samples"][0]["value"], "999")

    def test_result_to_sarif_maps_failures_and_warnings(self) -> None:
        sarif = result_to_sarif(
            {
                "failures": [{"type": "excel_error", "location": "Main!B2", "message": "Found #REF!"}],
                "warnings": [{"type": "volatile_formulas", "message": "2 volatile formulas"}],
            },
            delivered_path="dir/delivered.xlsx",
        )
        self.assertEqual(sarif["version"], "2.1.0")
        results = sarif["runs"][0]["results"]
        self.assertEqual(len(results), 2)
        self.assertEqual(results[0]["level"], "error")
        self.assertEqual(results[0]["locations"][0]["physicalLocation"]["artifactLocation"]["uri"], "delivered.xlsx")
        self.assertIn("Main!B2", results[0]["message"]["text"])
        self.assertEqual(results[1]["level"], "warning")

    def test_cli_hygiene_and_sarif_flags(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            xlsx = root / "clean.xlsx"
            sarif_out = root / "verify.sarif"
            wb = Workbook()
            ws = wb.active
            ws.title = "S"
            ws["A1"] = "=TODAY()"
            wb.save(xlsx)

            proc = subprocess.run(
                [
                    sys.executable, "-B", str(ROOT / "audit_verify.py"),
                    "verify", "--delivered", str(xlsx),
                    "--check-hygiene", "--sarif", str(sarif_out),
                ],
                capture_output=True, text=True, encoding="utf-8",
            )
            self.assertEqual(proc.returncode, 0, proc.stderr or proc.stdout)
            payload = json.loads(proc.stdout)
            self.assertEqual(payload["checks"]["hygiene"]["volatileFormulas"]["count"], 1)
            self.assertTrue(sarif_out.is_file())
            sarif = json.loads(sarif_out.read_text(encoding="utf-8"))
            self.assertEqual(sarif["version"], "2.1.0")
            self.assertTrue(any(r["ruleId"] == "volatile_formulas" for r in sarif["runs"][0]["results"]))


if __name__ == "__main__":
    unittest.main()
