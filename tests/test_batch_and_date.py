"""R6 + R7 回归测试：excel_batch.ps1 日期写入/懒加载 + verify-batch 完整结果与异常隔离。

所有工作簿均在临时目录由 openpyxl 动态生成，不含真实客户数据。
"""

from __future__ import annotations

import argparse
import datetime
import functools
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any, Dict, List
from unittest import mock

import openpyxl


TESTS_DIR = Path(__file__).resolve().parent
TOOLS_DIR = TESTS_DIR.parent
VERIFY_PY = TOOLS_DIR / "audit_verify.py"
EXCEL_BATCH_PS1 = TOOLS_DIR / "excel_batch.ps1"
EXCEL_COMMON_PS1 = TOOLS_DIR / "excel_com_common.ps1"
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import audit_verify


def _ps_quote(value: str) -> str:
    return value.replace("'", "''")


def _run_powershell(command: str, *, cwd: Path | None = None, timeout: int = 180) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [
            "powershell.exe",
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-Command",
            command,
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        cwd=str(cwd) if cwd else None,
        timeout=timeout,
    )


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


def _run_verify_cli(args: List[str]) -> tuple[int, Dict[str, Any]]:
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    proc = subprocess.run(
        [sys.executable, "-B", str(VERIFY_PY), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        env=env,
    )
    try:
        payload = json.loads(proc.stdout)
    except json.JSONDecodeError as exc:
        raise AssertionError(
            f"audit_verify.py 未输出合法 JSON。\nrc={proc.returncode}\nstdout={proc.stdout}\nstderr={proc.stderr}"
        ) from exc
    return proc.returncode, payload


def _save_ok_workbook(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细表"
    ws.append(["项目", "金额"])
    ws.append(["甲", 10])
    ws.append(["乙", 20])
    ws.append(["合计", "=SUM(B2:B3)"])
    wb.save(path)


def _save_failing_workbook(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "问题表"
    ws.append(["项目", "金额"])
    ws.append(["XXXX", 10])
    ws.append(["错误公式", "=#REF!"])
    wb.save(path)


def _save_placeholder_workbook(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "占位表"
    ws.append(["项目", "金额"])
    ws.append(["XXXX", 10])
    ws.append(["合计", "=SUM(B2:B2)"])
    wb.save(path)


class TestExcelBatchScript(unittest.TestCase):
    def test_ps1_syntax_parse_ps51(self) -> None:
        cmd = (
            "$ErrorActionPreference = 'Stop'; "
            "try { "
            "$null = [scriptblock]::Create((Get-Content -Raw -LiteralPath "
            f"'{_ps_quote(str(EXCEL_BATCH_PS1))}' -Encoding UTF8)); "
            "Write-Output 'PS5_PARSE_OK' "
            "} catch { Write-Error $_.Exception.Message; exit 1 }"
        )
        proc = _run_powershell(cmd)
        self.assertEqual(proc.returncode, 0, f"PowerShell 5.1 语法解析失败：{proc.stderr}")
        self.assertIn("PS5_PARSE_OK", proc.stdout)

    def test_vb_assembly_loaded_lazily_only_inside_bulk_writer(self) -> None:
        # R6 之后 Set-RangeValue2Bulk 已抽到公共模块；懒加载断言随函数迁移到公共模块。
        text = EXCEL_COMMON_PS1.read_text(encoding="utf-8-sig")
        pattern = re.compile(r"^(\s*)Add-Type\s+-AssemblyName\s+Microsoft\.VisualBasic\s*$", re.MULTILINE)
        matches = list(pattern.finditer(text))
        self.assertEqual(len(matches), 1, "Microsoft.VisualBasic 应且只应按需加载一次")
        self.assertTrue(matches[0].group(1), "Add-Type 不能在顶层，必须在函数内部缩进")
        line_no = text.count("\n", 0, matches[0].start()) + 1
        before = text.splitlines()[: line_no - 1]
        last_func = None
        for line in before:
            m = re.match(r"^function\s+([A-Za-z0-9_-]+)", line)
            if m:
                last_func = m.group(1)
        self.assertEqual(last_func, "Set-RangeValue2Bulk")
        self.assertNotRegex(
            text.splitlines()[0] + "\n" + "\n".join(before[:10]),
            r"(?m)^\s*Add-Type\s+-AssemblyName\s+Microsoft\.VisualBasic",
        )
        self.assertIn("$script:VbLoaded", text)
        batch_text = EXCEL_BATCH_PS1.read_text(encoding="utf-8-sig")
        self.assertNotIn("Add-Type", batch_text, "excel_batch.ps1 不应再直接加载任何程序集")
        self.assertIn("excel_com_common.ps1", batch_text)

    @unittest.skipUnless(_excel_available(), "本机未安装桌面 Excel")
    def test_excel_date_true_roundtrip_and_invalid_date_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            tpl = tdir / "date_template.xlsx"
            out = tdir / "date_out.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "日期表"
            ws["A1"].number_format = "yyyy-mm-dd"
            ws["B1"] = "=YEAR(A1)"
            wb.save(tpl)

            valid_manifest = tdir / "valid_manifest.json"
            valid_manifest.write_text(
                json.dumps(
                    {
                        "jobs": [
                            {
                                "templatePath": str(tpl),
                                "outputPath": str(out),
                                "sheets": [
                                    {
                                        "sheet": "日期表",
                                        "plan": [
                                            {
                                                "row": 0,
                                                "cells": [
                                                    {"col": 0, "value": "2024-12-31", "date": True},
                                                    {"col": 2, "value": "2024-12-31", "text": True},
                                                    {"col": 3, "value": 123},
                                                    {"col": 4, "value": 456},
                                                ],
                                            }
                                        ],
                                    }
                                ],
                            }
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )

            ps1 = _ps_quote(str(EXCEL_BATCH_PS1))
            mf = _ps_quote(str(valid_manifest))
            cmd = (
                "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; "
                f"& '{ps1}' -Action fill-batch -ManifestPath '{mf}'; "
                "exit $LASTEXITCODE"
            )
            proc = _run_powershell(cmd, cwd=TOOLS_DIR)
            self.assertEqual(proc.returncode, 0, f"date:true 批量写入失败：{proc.stdout}\n{proc.stderr}")
            payload = json.loads(proc.stdout)
            self.assertTrue(payload["ok"])
            self.assertTrue(out.exists())

            wb_data = openpyxl.load_workbook(out, data_only=True)
            try:
                vals = wb_data["日期表"]
                a1 = vals["A1"].value
                if isinstance(a1, datetime.datetime):
                    a1 = a1.date()
                self.assertEqual(a1, datetime.date(2024, 12, 31))
                self.assertEqual(float(vals["B1"].value), 2024.0)
                self.assertEqual(vals["C1"].value, "2024-12-31")
                self.assertIsInstance(vals["C1"].value, str)
                self.assertEqual(vals["D1"].value, 123)
                self.assertEqual(vals["E1"].value, 456)
            finally:
                wb_data.close()

            wb_fmt = openpyxl.load_workbook(out, data_only=False)
            try:
                self.assertEqual(
                    wb_fmt["日期表"]["A1"].number_format.replace("\\", ""),
                    "yyyy-mm-dd",
                )
            finally:
                wb_fmt.close()

            invalid_manifest = tdir / "invalid_manifest.json"
            invalid_manifest.write_text(
                json.dumps(
                    {
                        "jobs": [
                            {
                                "templatePath": str(tpl),
                                "outputPath": str(tdir / "bad_1900.xlsx"),
                                "sheets": [
                                    {
                                        "sheet": "日期表",
                                        "plan": [
                                            {
                                                "row": 0,
                                                "cells": [{"col": 0, "value": "1900-02-28", "date": True}],
                                            }
                                        ],
                                    }
                                ],
                            },
                            {
                                "templatePath": str(tpl),
                                "outputPath": str(tdir / "bad_format.xlsx"),
                                "sheets": [
                                    {
                                        "sheet": "日期表",
                                        "plan": [
                                            {
                                                "row": 0,
                                                "cells": [{"col": 0, "value": "2024-13-45", "date": True}],
                                            }
                                        ],
                                    }
                                ],
                            },
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            bad_cmd = (
                "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; "
                f"& '{ps1}' -Action fill-batch -ManifestPath '{_ps_quote(str(invalid_manifest))}'; "
                "exit $LASTEXITCODE"
            )
            bad_proc = _run_powershell(bad_cmd, cwd=TOOLS_DIR)
            self.assertEqual(bad_proc.returncode, 1, f"非法日期未被拒绝：{bad_proc.stdout}\n{bad_proc.stderr}")
            bad_payload = json.loads(bad_proc.stdout)
            self.assertFalse(bad_payload["ok"])
            self.assertEqual(len(bad_payload["results"]), 2)
            for entry in bad_payload["results"]:
                self.assertFalse(entry["ok"])
                self.assertIn("date: true", entry["error"])
            self.assertFalse((tdir / "bad_1900.xlsx").exists())
            self.assertFalse((tdir / "bad_format.xlsx").exists())


class TestVerifyBatchFullResults(unittest.TestCase):
    def _make_fixtures(self, tmpdir: Path) -> Dict[str, Path]:
        pass_path = tmpdir / "pass.xlsx"
        fail_path = tmpdir / "fail.xlsx"
        allow_path = tmpdir / "allow.xlsx"
        _save_ok_workbook(pass_path)
        _save_failing_workbook(fail_path)
        _save_placeholder_workbook(allow_path)
        return {
            "pass": pass_path,
            "fail": fail_path,
            "allow": allow_path,
            "missing": tmpdir / "missing.xlsx",
        }

    def _write_manifest(self, tmpdir: Path, files: Dict[str, Path]) -> Path:
        manifest = tmpdir / "batch_manifest.json"
        manifest.write_text(
            json.dumps(
                {
                    "jobs": [
                        {"delivered": str(files["pass"])},
                        {"delivered": str(files["fail"])},
                        {"delivered": str(files["allow"]), "allowPlaceholders": True},
                        {"delivered": str(files["missing"])},
                    ]
                },
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )
        return manifest

    def test_full_results_match_verify_one_and_isolate_missing_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmpdir = Path(tmp)
            files = self._make_fixtures(tmpdir)
            manifest = self._write_manifest(tmpdir, files)

            rc, payload = _run_verify_cli(
                ["verify-batch", "--manifest", str(manifest), "--max-workers", "2", "--full-results"]
            )
            self.assertEqual(rc, 1)
            self.assertFalse(payload["passed"])
            self.assertEqual(payload["total"], 4)
            self.assertEqual(payload["passedCount"], 2)
            self.assertEqual(payload["failedCount"], 2)
            self.assertEqual(len(payload["results"]), 4)

            resolved_order = [
                str(files["pass"].resolve()),
                str(files["fail"].resolve()),
                str(files["allow"].resolve()),
                str(files["missing"]),
            ]
            self.assertEqual([r["delivered"] for r in payload["results"]], resolved_order)

            expected_specs = [
                ("pass", False),
                ("fail", False),
                ("allow", True),
            ]
            for idx, (name, allow_placeholders) in enumerate(expected_specs):
                entry = dict(payload["results"][idx])
                standalone = audit_verify.verify_one(
                    delivered=str(files[name]),
                    allow_placeholders=allow_placeholders,
                )
                self.assertEqual(entry.pop("exitCode"), 0 if standalone["passed"] else 1)
                self.assertEqual(entry, standalone, f"{name} 的批量完整结果应与单独 verify_one 逐字段一致")

            missing = payload["results"][3]
            self.assertFalse(missing["passed"])
            self.assertEqual(missing["exitCode"], 1)
            self.assertEqual(missing["template"], None)
            self.assertEqual(missing["checks"], {})
            self.assertEqual(missing["warnings"], [])
            self.assertIn("交付文件不存在", missing["error"])
            self.assertEqual(missing["failures"], [{"type": "verify_error", "message": missing["error"]}])

    def test_default_compact_results_shape_unchanged(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmpdir = Path(tmp)
            files = self._make_fixtures(tmpdir)
            manifest = self._write_manifest(tmpdir, files)

            rc_compact, compact = _run_verify_cli(
                ["verify-batch", "--manifest", str(manifest), "--max-workers", "2"]
            )
            self.assertEqual(rc_compact, 1)
            self.assertEqual(
                set(compact.keys()),
                {"passed", "command", "total", "passedCount", "failedCount", "elapsedMs", "results"},
            )
            for entry in compact["results"]:
                self.assertEqual(
                    set(entry.keys()),
                    {"delivered", "passed", "failureCount", "warningCount", "failures"},
                )
                self.assertNotIn("exitCode", entry)
                self.assertNotIn("checks", entry)
                self.assertEqual(entry["failureCount"], len(entry["failures"]))

            self.assertTrue(compact["results"][0]["passed"])
            self.assertEqual(compact["results"][0]["failureCount"], 0)
            self.assertFalse(compact["results"][1]["passed"])
            self.assertGreaterEqual(compact["results"][1]["failureCount"], 1)
            self.assertTrue(compact["results"][2]["passed"])
            self.assertFalse(compact["results"][3]["passed"])
            self.assertEqual(compact["results"][3]["failureCount"], 1)
            self.assertEqual(compact["results"][3]["failures"][0]["type"], "verify_error")

    def test_manifest_cache_dir_falls_back_to_cli_cache_dir(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmpdir = Path(tmp)
            global_cache = tmpdir / "global_cache"
            item_cache = tmpdir / "item_cache"
            manifest = tmpdir / "cache_manifest.json"
            manifest.write_text(
                json.dumps(
                    {
                        "jobs": [
                            {"delivered": str(tmpdir / "fallback.xlsx")},
                            {"delivered": str(tmpdir / "override.xlsx"), "cacheDir": str(item_cache)},
                        ]
                    }
                ),
                encoding="utf-8",
            )
            args = argparse.Namespace(
                dir=None,
                manifest=str(manifest),
                stale_year=None,
                cutoff=None,
                tieout=None,
                allow_placeholders=False,
                recalc=False,
                max_workers=1,
                cache_dir=str(global_cache),
                full_results=True,
            )
            seen: List[Dict[str, Any]] = []

            def fake_batch_one(**kwargs: Any) -> Dict[str, Any]:
                seen.append(kwargs)
                return {
                    "passed": True,
                    "delivered": kwargs["delivered"],
                    "template": kwargs.get("template"),
                    "checks": {},
                    "failures": [],
                    "warnings": [],
                }

            with mock.patch.object(audit_verify, "_verify_batch_one", side_effect=fake_batch_one):
                out = audit_verify.run_verify_batch(args)

            self.assertEqual(len(seen), 2)
            self.assertEqual(seen[0]["cache_dir"], global_cache)
            self.assertEqual(seen[1]["cache_dir"], item_cache)
            self.assertEqual([r["delivered"] for r in out["results"]], [str(tmpdir / "fallback.xlsx"), str(tmpdir / "override.xlsx")])
            self.assertEqual([r["exitCode"] for r in out["results"]], [0, 0])

    def test_verify_batch_process_mode_full_results(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmpdir = Path(tmp)
            files = self._make_fixtures(tmpdir)
            manifest = self._write_manifest(tmpdir, files)
            env = dict(os.environ)
            env["PYTHONIOENCODING"] = "utf-8"
            env["AUDIT_VERIFY_BATCH_MODE"] = "process"
            proc = subprocess.run(
                [
                    sys.executable,
                    "-B",
                    str(VERIFY_PY),
                    "verify-batch",
                    "--manifest",
                    str(manifest),
                    "--max-workers",
                    "2",
                    "--full-results",
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                env=env,
            )
            self.assertEqual(proc.returncode, 1, f"process 模式返回码异常：{proc.stdout}\n{proc.stderr}")
            payload = json.loads(proc.stdout)
            self.assertEqual(payload["total"], 4)
            self.assertEqual(payload["passedCount"], 2)
            self.assertEqual(payload["failedCount"], 2)
            self.assertTrue(payload["results"][0]["passed"])
            self.assertFalse(payload["results"][1]["passed"])
            self.assertTrue(payload["results"][2]["passed"])
            self.assertFalse(payload["results"][3]["passed"])
            self.assertEqual(payload["results"][3]["failures"][0]["type"], "verify_error")


if __name__ == "__main__":
    unittest.main(verbosity=2)
