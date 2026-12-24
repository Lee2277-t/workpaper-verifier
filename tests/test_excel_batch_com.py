"""真机回归：fill-batch 日期/金额回读、多区域公式计数、错误公式与失败拦截。"""

from __future__ import annotations

import datetime
import hashlib
import json
import tempfile
import unittest
from pathlib import Path

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils.datetime import CALENDAR_MAC_1904

if __package__:
    from .test_excel_daemon import EXCEL_BATCH_PS1, _excel_available, _ps_quote, _run_powershell
else:
    from test_excel_daemon import EXCEL_BATCH_PS1, _excel_available, _ps_quote, _run_powershell


def _save_template(path: Path, *, formulas: bool, mac: bool = False) -> None:
    wb = openpyxl.Workbook()
    if mac:
        wb.epoch = CALENDAR_MAC_1904
    ws = wb.active
    ws.title = "明细表"
    ws["A1"], ws["B1"], ws["C1"] = "项目", "日期", "金额"
    ws["A1"].font = Font(bold=True)
    ws["A2"], ws["A3"] = "甲", "乙"
    for row in (2, 3, 6):
        ws[f"B{row}"].number_format = "yyyy-mm-dd"
        ws[f"C{row}"].number_format = "#,##0.00"
    if formulas:
        ws["D2"], ws["D3"] = "=C2*2", "=C3*2"
        ws["F2"], ws["H2"] = "=SUM(C2:C3)", "=YEAR(B2)"
    wb.save(path)
    wb.close()


def _job(template: Path, output: Path, plan: list) -> dict:
    return {"templatePath": str(template), "outputPath": str(output),
            "sheets": [{"sheet": "明细表", "plan": plan}]}


class TestExcelBatchCom(unittest.TestCase):
    @unittest.skipUnless(_excel_available(), "本机未安装桌面 Excel")
    def test_fill_batch_dates_formulas_errors_and_guards(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            tpl, tpl_err = root / "tpl.xlsx", root / "tpl_err.xlsx"
            _save_template(tpl, formulas=True)
            _save_template(tpl_err, formulas=False)
            tpl_mac = root / "mac.xlsx"
            _save_template(tpl_mac, formulas=True, mac=True)
            before = {p: hashlib.sha256(p.read_bytes()).hexdigest() for p in (tpl, tpl_err, tpl_mac)}
            outs = {k: root / f"{k}.xlsx" for k in ("ok", "errors", "bad_date", "overwrite", "mac_ok", "too_early")}
            jobs = [
                _job(tpl, outs["ok"], [
                    {"row": 1, "cells": [{"col": 1, "value": "2024-12-31", "date": True}, {"col": 2, "value": 1250.5}]},
                    {"row": 2, "cells": [{"col": 1, "value": "2025-01-01", "date": True}, {"col": 2, "value": 2300}]}]),
                _job(tpl_err, outs["errors"], [
                    {"row": 1, "cells": [{"col": 4, "formula": "=1/0"}]},
                    {"row": 3, "cells": [{"col": 6, "formula": "=NA()"}]}]),
                _job(tpl, outs["bad_date"], [{"row": 1, "cells": [{"col": 1, "value": "2024-02-30", "date": True}]}]),
                _job(tpl, outs["overwrite"], [{"row": 1, "cells": [{"col": 3, "value": 99}]}]),
            ]
            # Two neighboring dates take the rectangular path, one isolated date uses a single cell.
            jobs.append(_job(tpl_mac, outs["mac_ok"], [
                {"row": 1, "cells": [{"col": 1, "value": "2025-01-01", "date": True}]},
                {"row": 2, "cells": [{"col": 1, "value": "2024-02-29", "date": True}]},
                {"row": 5, "cells": [{"col": 1, "value": "2026-01-01", "date": True}]},
            ]))
            jobs.append(_job(tpl_mac, outs["too_early"], [
                {"row": 1, "cells": [{"col": 1, "value": "1903-12-31", "date": True}]}
            ]))
            manifest = root / "manifest.json"
            manifest.write_text(json.dumps({"jobs": jobs}, ensure_ascii=False), encoding="utf-8")
            cmd = ("[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false); "
                   f"& '{_ps_quote(str(EXCEL_BATCH_PS1))}' -Action fill-batch "
                   f"-ManifestPath '{_ps_quote(str(manifest))}'; exit $LASTEXITCODE")
            proc = _run_powershell(cmd)
            self.assertEqual(proc.returncode, 1, f"{proc.stdout}\n{proc.stderr}")
            payload = json.loads(proc.stdout)
            self.assertFalse(payload["ok"])
            self.assertEqual([r["ok"] for r in payload["results"]], [True, False, False, False, True, False], payload)
            ok_entry, err_entry, date_entry, overwrite_entry, mac, early = payload["results"]

            # 1) 成功任务：日期/金额回读、样式保留、多区域公式计数与重算缓存。
            self.assertEqual((ok_entry["writtenCells"], ok_entry["formulaCount"], ok_entry["errorCount"]), (4, 4, 0))
            wb = openpyxl.load_workbook(outs["ok"], data_only=True)
            ws = wb["明细表"]
            self.assertIsInstance(ws["B2"].value, datetime.datetime)
            self.assertEqual((ws["B2"].value.date(), ws["B3"].value.date()),
                             (datetime.date(2024, 12, 31), datetime.date(2025, 1, 1)))
            self.assertEqual((float(ws["C2"].value), float(ws["C3"].value)), (1250.5, 2300.0))
            for coord, expected in (("D2", 2501.0), ("D3", 4600.0), ("F2", 3550.5), ("H2", 2024.0)):
                self.assertEqual(float(ws[coord].value), expected, coord)
            wb.close()
            wb = openpyxl.load_workbook(outs["ok"], data_only=False)
            ws = wb["明细表"]
            self.assertEqual(sorted(c.coordinate for row in ws.iter_rows() for c in row
                                    if isinstance(c.value, str) and c.value.startswith("=")),
                             ["D2", "D3", "F2", "H2"])
            self.assertEqual(ws["B2"].number_format.replace("\\", ""), "yyyy-mm-dd")
            self.assertEqual(ws["B3"].number_format.replace("\\", ""), "yyyy-mm-dd")
            self.assertEqual(ws["C2"].number_format, "#,##0.00")
            self.assertTrue(ws["A1"].font.bold)
            wb.close()

            # 2) 错误公式任务：输出保留，errorCount 与不相邻地址正确。
            self.assertTrue(outs["errors"].exists())
            self.assertFalse(err_entry["ok"])
            self.assertEqual(err_entry["errorCount"], 2)
            self.assertEqual({e["address"] for e in err_entry["errors"]}, {"E2", "G4"})

            # 3) 非法日期、覆盖原有公式：失败且无输出，原模板字节不变。
            self.assertFalse(date_entry["ok"])
            self.assertFalse(overwrite_entry["ok"])
            self.assertIn("date: true", date_entry["error"])
            self.assertIn("已有公式或内容", overwrite_entry["error"])
            self.assertFalse(outs["bad_date"].exists())
            self.assertFalse(outs["overwrite"].exists())
            self.assertEqual(mac["writtenCells"], 3)
            wb = openpyxl.load_workbook(outs["mac_ok"], data_only=True)
            ws = wb["明细表"]
            self.assertEqual(wb.epoch, CALENDAR_MAC_1904)
            self.assertEqual([ws[c].value.date() for c in ("B2", "B3", "B6")],
                             [datetime.date(2025, 1, 1), datetime.date(2024, 2, 29), datetime.date(2026, 1, 1)])
            self.assertEqual(ws["H2"].value, 2025)
            wb.close()
            self.assertIn("1904-01-01", early["error"])
            self.assertFalse(outs["too_early"].exists())
            for path, digest in before.items():
                self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(), digest, path.name)


if __name__ == "__main__":
    unittest.main(verbosity=2)
