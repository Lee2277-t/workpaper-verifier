import tempfile
import unittest
from pathlib import Path
import openpyxl
import audit_verify

SHEET = "固定资产折旧测算表（1）"
ROWS = [(f"资产{i}", 100 * i) for i in range(1, 6)]


class TestEqSum(unittest.TestCase):
    def _check(self, formula, sheet=SHEET, label="合计"):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = sheet
            ws["B5"], ws["E5"] = "资产名称", "审定原值"
            for idx, (name, val) in enumerate(ROWS, start=6):
                ws[f"B{idx}"], ws[f"E{idx}"] = name, val
            ws["A11"], ws["E11"] = label, formula
            wb.save(p)
            res = audit_verify.verify_one(delivered=str(p), stale_years=[], cutoff=None)
            return [f for f in res["failures"] if f.get("type") == "sum_range_truncated"]

    def test_truncated_and_abs_ref(self):
        for formula in ("=SUM(E8:E10)", "=SUM($E$8:$E$10)"):
            hits = self._check(formula)
            self.assertEqual(len(hits), 1)
            self.assertEqual(hits[0]["cell"], "E11")
            self.assertEqual(hits[0]["missedRows"], [6, 7])

    def test_interior_and_both_ends(self):
        self.assertEqual(self._check("=SUM(E6:E7)+SUM(E9:E10)")[0]["missedRows"], [8])
        self.assertEqual(self._check("=SUM(E7:E9)")[0]["missedRows"], [6, 10])

    def test_valid_and_ignored_cases(self):
        for kwargs in (
            {"formula": "=SUM(E6:E10)"},
            {"formula": "=SUM(E6:E7)+SUM(E8:E10)"},
            {"formula": "=SUM(E8:E10)", "sheet": "其他表"},
            {"formula": "=SUM(E8:E10)", "label": "小计"},
        ):
            self.assertEqual(self._check(**kwargs), [])


if __name__ == "__main__":
    unittest.main()
