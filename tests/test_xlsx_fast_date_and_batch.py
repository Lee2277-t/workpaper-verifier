"""R9 回归测试：xlsx_fast.py date:true 真日期序列写入 + patch-batch 批量补丁。

所有工作簿均在临时目录由 openpyxl 动态生成，不含真实客户数据。
"""

from __future__ import annotations

import datetime
import functools
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List

import openpyxl


TESTS_DIR = Path(__file__).resolve().parent
TOOLS_DIR = TESTS_DIR.parent
XLSX_FAST_PY = TOOLS_DIR / "xlsx_fast.py"
EXCEL_BATCH_PS1 = TOOLS_DIR / "excel_batch.ps1"
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import audit_verify
import xlsx_fast


def _ps_quote(value: str) -> str:
    return value.replace("'", "''")


@functools.lru_cache(maxsize=None)
def _excel_available() -> bool:
    if os.name != "nt" or not shutil.which("powershell.exe"):
        return False
    try:
        proc = subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-NonInteractive",
                "-Command",
                "if ([Type]::GetTypeFromProgID('Excel.Application')) { exit 0 } else { exit 3 }",
            ],
            capture_output=True,
            timeout=30,
        )
        return proc.returncode == 0
    except Exception:
        return False


def _run_xlsx_fast_cli(args: List[str]) -> tuple[int, Dict[str, Any]]:
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    proc = subprocess.run(
        [sys.executable, "-B", str(XLSX_FAST_PY), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        env=env,
    )
    try:
        payload = json.loads(proc.stdout)
    except json.JSONDecodeError as exc:
        raise AssertionError(
            f"xlsx_fast.py 未输出合法 JSON。\nrc={proc.returncode}\nstdout={proc.stdout}\nstderr={proc.stderr}"
        ) from exc
    return proc.returncode, payload


def _save_date_template(path: Path, sheet_title: str = "日期表") -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_title
    ws["A1"].number_format = "yyyy-mm-dd"
    ws["B1"] = "=YEAR(A1)"
    ws["C1"].number_format = "General"
    ws["D1"] = "=C1+1"
    wb.save(path)


def _inject_date1904(xlsx_path: Path) -> None:
    """在 xl/workbook.xml 的 <workbookPr> 注入 date1904='1'。"""
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        items = {item.filename: zin.read(item.filename) for item in zin.infolist()}
    wb_xml = items["xl/workbook.xml"].decode("utf-8")
    if "<workbookPr" in wb_xml:
        wb_xml = wb_xml.replace("<workbookPr", "<workbookPr date1904=\"1\"", 1)
    else:
        wb_xml = wb_xml.replace("<sheets", "<workbookPr date1904=\"1\"/><sheets", 1)
    items["xl/workbook.xml"] = wb_xml.encode("utf-8")
    with zipfile.ZipFile(xlsx_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for fname, content in items.items():
            zout.writestr(fname, content)


class TestDateTrueWrite(unittest.TestCase):
    def test_date_true_xml_serial_format_formula_and_verify(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            tpl = tdir / "date_template.xlsx"
            out = tdir / "date_out.xlsx"
            _save_date_template(tpl)

            res = xlsx_fast.patch_xlsx_values_fast(
                tpl,
                out,
                {
                    "日期表": [
                        {"cell": "A1", "value": "2024-12-31", "date": True},
                        {"cell": "C1", "value": "2024-12-31", "date": True},
                    ]
                },
            )
            self.assertTrue(res["ok"])
            self.assertTrue(res["selfVerified"])

            # XML 级：真序列号数值节点，非 inlineStr 文本
            with zipfile.ZipFile(out, "r") as zf:
                sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
            self.assertIn("<v>45657</v>", sheet_xml)
            self.assertNotIn("inlineStr", sheet_xml)
            self.assertNotIn("<is>", sheet_xml)
            self.assertNotIn("<is ", sheet_xml)

            wb = openpyxl.load_workbook(out, data_only=False)
            try:
                ws = wb["日期表"]
                a1 = ws["A1"].value
                if isinstance(a1, datetime.datetime):
                    a1 = a1.date()
                self.assertEqual(a1, datetime.date(2024, 12, 31))
                self.assertEqual(ws["A1"].number_format.replace("\\", ""), "yyyy-mm-dd")
                self.assertEqual(ws["B1"].value, "=YEAR(A1)")
                # General 格式格读出精确整数序列号
                self.assertEqual(ws["C1"].value, 45657)
                self.assertIsInstance(ws["C1"].value, int)
                self.assertEqual(ws["D1"].value, "=C1+1")
            finally:
                wb.close()

            verify = audit_verify.verify_one(delivered=str(out))
            self.assertTrue(verify["passed"], json.dumps(verify, ensure_ascii=False))

    def test_invalid_date_inputs_rejected_without_output(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            tpl = tdir / "date_template.xlsx"
            _save_date_template(tpl)

            invalid_values: List[Any] = [
                "1900-02-28",
                "2024-13-01",
                "2024/12/31",
                "not-a-date",
                45657,
            ]
            for idx, bad_val in enumerate(invalid_values):
                out = tdir / f"bad_{idx}.xlsx"
                with self.subTest(value=bad_val):
                    with self.assertRaises(ValueError) as ctx:
                        xlsx_fast.patch_xlsx_values_fast(
                            tpl,
                            out,
                            {"日期表": [{"cell": "A1", "value": bad_val, "date": True}]},
                        )
                    self.assertIn("date: true", str(ctx.exception))
                    self.assertFalse(out.exists(), f"非法日期不应落盘：{bad_val!r}")

            # text:true 与 date:true 冲突
            conflict_out = tdir / "conflict.xlsx"
            with self.assertRaises(ValueError):
                xlsx_fast.patch_xlsx_values_fast(
                    tpl,
                    conflict_out,
                    {
                        "日期表": [
                            {
                                "cell": "A1",
                                "value": "2024-12-31",
                                "date": True,
                                "text": True,
                            }
                        ]
                    },
                )
            self.assertFalse(conflict_out.exists())

            # date1904 工作簿必须明确拒绝 date:true
            tpl_1904 = tdir / "date1904_template.xlsx"
            _save_date_template(tpl_1904)
            _inject_date1904(tpl_1904)
            out_1904 = tdir / "date1904_out.xlsx"
            with self.assertRaises(ValueError) as ctx:
                xlsx_fast.patch_xlsx_values_fast(
                    tpl_1904,
                    out_1904,
                    {"日期表": [{"cell": "A1", "value": "2024-12-31", "date": True}]},
                )
            self.assertIn("1904", str(ctx.exception))
            self.assertFalse(out_1904.exists())

    def test_values_exact_equal_date_semantics(self) -> None:
        eq = xlsx_fast._values_exact_equal
        # 文本（哪怕内容看起来像日期）必须拒绝
        self.assertFalse(eq(45657, False, "2024-12-31", is_date=True))
        self.assertFalse(eq(45657, False, "45657", is_date=True))
        # 非零时刻 datetime 拒绝
        self.assertFalse(
            eq(45657, False, datetime.datetime(2024, 12, 31, 1, 0, 0), is_date=True)
        )
        self.assertFalse(
            eq(45657, False, datetime.datetime(2024, 12, 31, 0, 0, 0, 1), is_date=True)
        )
        # 错日序列拒绝
        self.assertFalse(eq(45657, False, 45658, is_date=True))
        self.assertFalse(
            eq(45657, False, datetime.date(2025, 1, 1), is_date=True)
        )
        # 正确值通过
        self.assertTrue(eq(45657, False, datetime.date(2024, 12, 31), is_date=True))
        self.assertTrue(
            eq(45657, False, datetime.datetime(2024, 12, 31, 0, 0, 0), is_date=True)
        )
        self.assertTrue(eq(45657, False, 45657, is_date=True))
        self.assertTrue(eq(45657, False, 45657.0, is_date=True))
        self.assertTrue(eq(45657, False, Decimal("45657"), is_date=True))
        # bool 不算数值
        self.assertFalse(eq(1, False, True, is_date=True))
        # 非日期路径保持原语义
        self.assertTrue(eq("2024-12-31", True, "2024-12-31"))
        self.assertTrue(eq("123", False, 123.0))
        self.assertTrue(eq(None, False, None))


class TestPatchBatchCli(unittest.TestCase):
    def _write_batch_templates(self, tdir: Path) -> Dict[str, Path]:
        date_tpl = tdir / "tpl_date.xlsx"
        _save_date_template(date_tpl)

        text_tpl = tdir / "tpl_text.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "数据表"
        ws["A1"] = "项目"
        ws["B1"] = "编码"
        wb.save(text_tpl)

        formula_tpl = tdir / "tpl_formula.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "公式表"
        ws["A1"] = "=1+1"
        ws["B1"] = "保留"
        wb.save(formula_tpl)
        return {"date": date_tpl, "text": text_tpl, "formula": formula_tpl}

    def test_mixed_batch_order_isolation_and_verify(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            tpls = self._write_batch_templates(tdir)
            out_date = tdir / "out_date.xlsx"
            out_text = tdir / "out_text.xlsx"
            out_formula = tdir / "out_formula.xlsx"
            out_missing = tdir / "out_missing.xlsx"

            manifest = tdir / "batch_manifest.json"
            manifest.write_text(
                json.dumps(
                    {
                        "jobs": [
                            {
                                "template": "tpl_date.xlsx",
                                "output": "out_date.xlsx",
                                "updates": {
                                    "日期表": [
                                        {
                                            "cell": "A1",
                                            "value": "2024-12-31",
                                            "date": True,
                                        }
                                    ]
                                },
                            },
                            {
                                "template": "tpl_text.xlsx",
                                "output": "out_text.xlsx",
                                "updates": {
                                    "数据表": [
                                        {"cell": "A1", "value": 123},
                                        {
                                            "cell": "B1",
                                            "value": "000123",
                                            "text": True,
                                        },
                                    ]
                                },
                            },
                            {
                                "template": "tpl_formula.xlsx",
                                "output": "out_formula.xlsx",
                                "updates": {"公式表": [{"cell": "A1", "value": 5}]},
                            },
                            {
                                "template": "missing.xlsx",
                                "output": "out_missing.xlsx",
                                "updates": {"任意": [{"cell": "A1", "value": 1}]},
                            },
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8-sig",
            )

            rc, payload = _run_xlsx_fast_cli(
                ["patch-batch", "--manifest", str(manifest)]
            )
            self.assertEqual(rc, 1)
            self.assertFalse(payload["ok"])
            self.assertEqual(payload["command"], "patch-batch")
            self.assertEqual(payload["total"], 4)
            self.assertEqual(payload["passedCount"], 2)
            self.assertEqual(payload["failedCount"], 2)
            self.assertEqual([r["index"] for r in payload["results"]], [0, 1, 2, 3])
            self.assertEqual(
                [r["ok"] for r in payload["results"]],
                [True, True, False, False],
            )

            # 相对路径相对 manifest 所在目录解析
            self.assertEqual(
                payload["results"][0]["outputPath"], str(out_date.resolve())
            )
            self.assertEqual(
                payload["results"][1]["outputPath"], str(out_text.resolve())
            )

            # 正常两份文件完整生成并通过 audit_verify
            self.assertTrue(out_date.exists())
            self.assertTrue(out_text.exists())
            self.assertTrue(payload["results"][0]["selfVerified"])
            self.assertTrue(payload["results"][1]["selfVerified"])
            verify_date = audit_verify.verify_one(delivered=str(out_date))
            verify_text = audit_verify.verify_one(delivered=str(out_text))
            self.assertTrue(
                verify_date["passed"], json.dumps(verify_date, ensure_ascii=False)
            )
            self.assertTrue(
                verify_text["passed"], json.dumps(verify_text, ensure_ascii=False)
            )

            wb_date = openpyxl.load_workbook(out_date, data_only=False)
            try:
                a1 = wb_date["日期表"]["A1"].value
                if isinstance(a1, datetime.datetime):
                    a1 = a1.date()
                self.assertEqual(a1, datetime.date(2024, 12, 31))
            finally:
                wb_date.close()
            wb_text = openpyxl.load_workbook(out_text, data_only=False)
            try:
                self.assertEqual(wb_text["数据表"]["A1"].value, 123)
                self.assertEqual(wb_text["数据表"]["B1"].value, "000123")
            finally:
                wb_text.close()

            # 失败两份未生成文件
            self.assertFalse(out_formula.exists())
            self.assertFalse(out_missing.exists())
            self.assertIn("公式", payload["results"][2]["error"])
            self.assertIn("找不到模板", payload["results"][3]["error"])

    def test_top_level_list_manifest_supported(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            tpl = tdir / "tpl.xlsx"
            out = tdir / "out.xlsx"
            _save_date_template(tpl)
            manifest = tdir / "list_manifest.json"
            manifest.write_text(
                json.dumps(
                    [
                        {
                            "templatePath": str(tpl),
                            "outputPath": str(out),
                            "updates": {
                                "日期表": [
                                    {
                                        "cell": "A1",
                                        "value": "2024-12-31",
                                        "date": True,
                                    }
                                ]
                            },
                        }
                    ],
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            rc, payload = _run_xlsx_fast_cli(
                ["patch-batch", "--manifest", str(manifest)]
            )
            self.assertEqual(rc, 0, json.dumps(payload, ensure_ascii=False))
            self.assertTrue(payload["ok"])
            self.assertEqual(payload["passedCount"], 1)
            self.assertEqual(payload["failedCount"], 0)
            self.assertTrue(out.exists())

    def test_empty_or_non_list_jobs_rejected(self) -> None:
        res_empty = xlsx_fast.patch_xlsx_batch_fast([])
        self.assertFalse(res_empty["ok"])
        self.assertIn("error", res_empty)
        res_bad = xlsx_fast.patch_xlsx_batch_fast({})  # type: ignore[arg-type]
        self.assertFalse(res_bad["ok"])
        self.assertIn("error", res_bad)

        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            manifest = tdir / "empty_manifest.json"
            manifest.write_text(json.dumps({"jobs": []}), encoding="utf-8")
            rc, payload = _run_xlsx_fast_cli(
                ["patch-batch", "--manifest", str(manifest)]
            )
            self.assertEqual(rc, 1)
            self.assertFalse(payload["ok"])
            self.assertIn("error", payload)


class TestExcelRecalcDateTrue(unittest.TestCase):
    @unittest.skipUnless(_excel_available(), "本机未安装桌面 Excel")
    def test_patch_date_true_then_excel_recalc(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            tpl = tdir / "date_template.xlsx"
            out = tdir / "date_out.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "日期表"
            ws["A1"].number_format = "yyyy-mm-dd"
            ws["B1"] = "=YEAR(A1)"
            ws["C1"].number_format = "yyyy-mm-dd"
            ws["D1"].number_format = "yyyy-mm-dd"
            ws["D1"] = "=A1+1"
            wb.save(tpl)

            manifest = tdir / "patch_manifest.json"
            manifest.write_text(
                json.dumps(
                    {
                        "updates": {
                            "日期表": [
                                {
                                    "cell": "A1",
                                    "value": "2024-12-31",
                                    "date": True,
                                }
                            ]
                        }
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            rc, payload = _run_xlsx_fast_cli(
                [
                    "patch",
                    "--template",
                    str(tpl),
                    "--output",
                    str(out),
                    "--manifest",
                    str(manifest),
                ]
            )
            self.assertEqual(rc, 0, json.dumps(payload, ensure_ascii=False))
            self.assertTrue(payload["ok"])
            self.assertTrue(out.exists())

            ps1 = _ps_quote(str(EXCEL_BATCH_PS1))
            out_q = _ps_quote(str(out))
            cmd = (
                "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; "
                f"& '{ps1}' -Action recalc -WorkbookPath '{out_q}'; "
                "exit $LASTEXITCODE"
            )
            proc = subprocess.run(
                [
                    "powershell.exe",
                    "-NoProfile",
                    "-NonInteractive",
                    "-ExecutionPolicy",
                    "Bypass",
                    "-Command",
                    cmd,
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=180,
            )
            self.assertEqual(
                proc.returncode,
                0,
                f"Excel 重算失败：{proc.stdout}\n{proc.stderr}",
            )

            wb_data = openpyxl.load_workbook(out, data_only=True)
            try:
                ws_data = wb_data["日期表"]
                self.assertEqual(float(ws_data["B1"].value), 2024.0)
                c1 = ws_data["D1"].value
                if isinstance(c1, datetime.datetime):
                    c1 = c1.date()
                self.assertEqual(c1, datetime.date(2025, 1, 1))
            finally:
                wb_data.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)
