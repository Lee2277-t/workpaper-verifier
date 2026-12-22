"""Excel COM 守护进程测试：静态/单元/真实桌面 Excel 集成。

静态与单元测试不依赖 Excel；真实 Excel 集成测试仅在 Windows + 本机桌面 Excel
可用时运行，并使用隔离的随机管道名，绝不干扰默认管道。
"""

from __future__ import annotations

import functools
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import unittest
import uuid
from pathlib import Path
from typing import Any, Dict, List, Tuple
from unittest import mock

import openpyxl


TESTS_DIR = Path(__file__).resolve().parent
TOOLS_DIR = TESTS_DIR.parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import audit_verify
import excel_daemon_client as daemon_client

EXCEL_COMMON_PS1 = TOOLS_DIR / "excel_com_common.ps1"
EXCEL_BATCH_PS1 = TOOLS_DIR / "excel_batch.ps1"
EXCEL_DAEMON_PS1 = TOOLS_DIR / "excel_daemon.ps1"
DAEMON_CLIENT_PY = TOOLS_DIR / "excel_daemon_client.py"


def _ps_quote(value: str) -> str:
    return value.replace("'", "''")


def _run_powershell(command: str, timeout: int = 180) -> subprocess.CompletedProcess[str]:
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
        timeout=timeout,
    )


def _run_client(args: List[str], timeout: int = 120) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, "-B", str(DAEMON_CLIENT_PY), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
    )


def _parse_json(proc: subprocess.CompletedProcess[str]) -> Dict[str, Any]:
    try:
        payload = json.loads(proc.stdout)
    except json.JSONDecodeError as exc:
        raise AssertionError(
            f"命令未输出合法 JSON。\nrc={proc.returncode}\nstdout={proc.stdout}\nstderr={proc.stderr}"
        ) from exc
    return payload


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


def _unique_pipe() -> str:
    return "wqf-excel-daemon-test-" + uuid.uuid4().hex[:12]


def _make_template(path: Path, *, with_error: bool = False) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细表"
    ws["A1"] = "项目"
    ws["B1"] = "金额"
    ws["A2"] = "甲"
    ws["A3"] = "乙"
    ws["A4"] = "合计"
    ws["B4"] = "=SUM(B2:B3)"
    if with_error:
        ws["A6"] = "错误"
        ws["B6"] = "=1/0"
    wb.save(path)


def _make_fill_manifest(path: Path, template_path: Path, output_path: Path) -> None:
    data = {
        "jobs": [
            {
                "templatePath": str(template_path),
                "outputPath": str(output_path),
                "sheets": [
                    {
                        "sheet": "明细表",
                        "plan": [
                            {"row": 1, "cells": [{"col": 1, "value": 10}]},
                            {"row": 2, "cells": [{"col": 1, "value": 20}]},
                        ],
                    }
                ],
            }
        ]
    }
    path.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")


def _run_batch_fill(manifest_path: Path) -> Tuple[int, Dict[str, Any]]:
    command = (
        "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; "
        f"& '{_ps_quote(str(EXCEL_BATCH_PS1))}' -Action fill-batch "
        f"-ManifestPath '{_ps_quote(str(manifest_path))}'; exit $LASTEXITCODE"
    )
    proc = _run_powershell(command)
    return proc.returncode, _parse_json(proc)


def _strip_timing(entry: Dict[str, Any]) -> Dict[str, Any]:
    result = dict(entry)
    result.pop("elapsedMs", None)
    return result


def _comparable_result(entry: Dict[str, Any]) -> Dict[str, Any]:
    result = _strip_timing(entry)
    result.pop("outputPath", None)
    return result


def _normalize_cell(value: Any) -> Any:
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if hasattr(value, "isoformat"):
        return value.isoformat()
    return value


def _workbook_snapshot(path: Path) -> Dict[Tuple[str, str], Tuple[Any, Any]]:
    wb_values = openpyxl.load_workbook(path, data_only=True)
    wb_formulas = openpyxl.load_workbook(path, data_only=False)
    try:
        snapshot: Dict[Tuple[str, str], Tuple[Any, Any]] = {}
        for ws in wb_formulas.worksheets:
            ws_values = wb_values[ws.title]
            for row in ws.iter_rows():
                for cell in row:
                    cached = ws_values[cell.coordinate].value
                    formula = cell.value
                    if cached is not None or formula is not None:
                        snapshot[(ws.title, cell.coordinate)] = (
                            _normalize_cell(cached),
                            _normalize_cell(formula),
                        )
        return snapshot
    finally:
        wb_values.close()
        wb_formulas.close()


class TestExcelDaemonStatic(unittest.TestCase):
    @unittest.skipUnless(
        os.name == "nt" and shutil.which("powershell.exe"),
        "需要 Windows PowerShell 5.1 解析器",
    )
    def test_ps51_syntax_parse_all_scripts(self) -> None:
        paths = "|".join(
            _ps_quote(str(path))
            for path in (EXCEL_COMMON_PS1, EXCEL_BATCH_PS1, EXCEL_DAEMON_PS1)
        )
        command = (
            "$ErrorActionPreference = 'Stop'; "
            f"$paths = '{paths}' -split '\\|'; "
            "foreach ($p in $paths) { "
            "$tokens = $null; $errors = $null; "
            "[void][System.Management.Automation.Language.Parser]::ParseFile($p, [ref]$tokens, [ref]$errors); "
            "if ($errors.Count -gt 0) { "
            "Write-Output ('PARSE_ERR ' + $p + ' ' + (($errors | ForEach-Object { $_.Message }) -join '; ')); exit 1 "
            "} "
            "}; Write-Output 'PS51_PARSE_OK'"
        )
        proc = _run_powershell(command)
        self.assertEqual(proc.returncode, 0, f"PowerShell 5.1 语法解析失败：{proc.stdout}\n{proc.stderr}")
        self.assertIn("PS51_PARSE_OK", proc.stdout)

    def test_daemon_pipe_acl_and_single_instance(self) -> None:
        text = EXCEL_DAEMON_PS1.read_text(encoding="utf-8-sig")
        self.assertIn("[System.Security.Principal.WindowsIdentity]::GetCurrent().User", text)
        self.assertIn("[System.IO.Pipes.PipeAccessRule]::new(", text)
        self.assertIn("[System.IO.Pipes.PipeAccessRights]::FullControl", text)
        self.assertIn("[System.Security.AccessControl.AccessControlType]::Allow", text)
        self.assertEqual(text.count(".AddAccessRule("), 1, "只能有一条管道访问规则")
        self.assertNotRegex(text, r"Everyone|BuiltinUsers|WorldSid|WellKnownSidType")
        constructor = re.search(
            r"\[System\.IO\.Pipes\.NamedPipeServerStream\]::new\((.*?)\)",
            text,
            re.DOTALL,
        )
        self.assertIsNotNone(constructor, "应使用 NamedPipeServerStream 构造函数")
        arguments = constructor.group(1)
        self.assertIn("[System.IO.Pipes.PipeDirection]::InOut", arguments)
        self.assertRegex(
            arguments,
            r"PipeDirection\]::InOut,\s*1,\s*\[System\.IO\.Pipes\.PipeTransmissionMode\]::Byte",
            "maxNumberOfServerInstances 必须为 1（严格串行）",
        )
        self.assertIn("[System.IO.Pipes.PipeOptions]::Asynchronous", arguments)
        self.assertGreaterEqual(arguments.count("65536"), 2)

    def test_vb_lazy_loading_and_common_contract(self) -> None:
        common_text = EXCEL_COMMON_PS1.read_text(encoding="utf-8-sig")
        pattern = re.compile(r"^(\s*)Add-Type\s+-AssemblyName\s+Microsoft\.VisualBasic\s*$", re.MULTILINE)
        matches = list(pattern.finditer(common_text))
        self.assertEqual(len(matches), 1, "Microsoft.VisualBasic 应且只应按需加载一次")
        self.assertTrue(matches[0].group(1), "Add-Type 不能在顶层，必须在函数内部缩进")
        line_no = common_text.count("\n", 0, matches[0].start()) + 1
        before = common_text.splitlines()[: line_no - 1]
        last_function = None
        for line in before:
            match = re.match(r"^function\s+([A-Za-z0-9_-]+)", line)
            if match:
                last_function = match.group(1)
        self.assertEqual(last_function, "Set-RangeValue2Bulk")
        self.assertIn("$script:VbLoaded", common_text)
        self.assertIn(
            "function Invoke-RecalcJob($excel, [string]$WorkbookPath, [string]$OutputPath, [bool]$SkipFormulaAudit = $false)",
            common_text,
        )
        self.assertIn("function Get-ExcelProcessId($excel)", common_text)
        self.assertIn("function Close-ExcelApp($excel)", common_text)

        batch_text = EXCEL_BATCH_PS1.read_text(encoding="utf-8-sig")
        self.assertNotIn("Add-Type", batch_text)
        self.assertIn("excel_com_common.ps1", batch_text)
        self.assertIn("([bool]$SkipFormulaAudit)", batch_text)
        self.assertIn("$script:VbLoaded", batch_text)

        daemon_text = EXCEL_DAEMON_PS1.read_text(encoding="utf-8-sig")
        self.assertIn("excel_com_common.ps1", daemon_text)
        self.assertNotIn("Add-Type -AssemblyName Microsoft.VisualBasic", daemon_text)

    def test_daemon_protocol_guards_and_cleanup(self) -> None:
        text = EXCEL_DAEMON_PS1.read_text(encoding="utf-8-sig")
        for token in (
            "0x800706BA",
            "0x80010108",
            "-2147023174",
            "-2147417848",
            "WaitForPipeDrain",
            "Test-ExcelComAlive",
            "Close-ExcelApp $excel",
            "finally",
            "viaDaemon",
            "jobsCompleted",
            "idleTimeoutSeconds",
            "StateFile",
            "PipeAccessRule",
            "BeginWaitForConnection",
        ):
            self.assertIn(token, text)
        client_text = DAEMON_CLIENT_PY.read_text(encoding="utf-8")
        for token in (
            "DETACHED_PROCESS",
            "CREATE_NEW_PROCESS_GROUP",
            "CREATE_NO_WINDOW",
            "stdin=subprocess.DEVNULL",
            "stdout=subprocess.DEVNULL",
            "stderr=subprocess.DEVNULL",
            "close_fds=True",
        ):
            self.assertIn(token, client_text)

    def test_new_implementation_files_have_no_local_absolute_paths(self) -> None:
        for path in (EXCEL_COMMON_PS1, EXCEL_BATCH_PS1, EXCEL_DAEMON_PS1, DAEMON_CLIENT_PY):
            text = path.read_text(encoding="utf-8-sig")
            self.assertIsNone(
                re.search(r"(?<![A-Za-z0-9_])[A-Za-z]:\\", text),
                f"{path.name} 不应包含本地绝对路径",
            )


class _FakePipe:
    instances: List["_FakePipe"] = []

    def __init__(self, response: bytes) -> None:
        self.response = response
        self.written = b""
        self.read_calls = 0
        _FakePipe.instances.append(self)

    def __enter__(self) -> "_FakePipe":
        return self

    def __exit__(self, *args: Any) -> bool:
        return False

    def write(self, data: bytes) -> int:
        self.written += data
        return len(data)

    def read(self, size: int) -> bytes:
        self.read_calls += 1
        if self.response:
            data = self.response
            self.response = b""
            return data
        return b""


class _PipeBusyError(OSError):
    winerror = 231


class TestExcelDaemonClientUnit(unittest.TestCase):
    def test_default_pipe_name_is_deterministic_and_shaped(self) -> None:
        name1 = daemon_client.default_pipe_name()
        name2 = daemon_client.default_pipe_name()
        self.assertEqual(name1, name2)
        self.assertRegex(name1, r"^wqf-excel-daemon-[0-9a-f]{12}$")

        with mock.patch.object(daemon_client.getpass, "getuser", return_value="unit-user"):
            name3 = daemon_client.default_pipe_name()
        repo_path = os.path.normcase(os.path.normpath(str(daemon_client.REPO_DIR.resolve())))
        expected = "wqf-excel-daemon-" + hashlib.sha256(
            ("unit-user" + repo_path).encode("utf-8")
        ).hexdigest()[:12]
        self.assertEqual(name3, expected)
        self.assertNotEqual(name1, name3)

    def test_pipe_name_override_precedence_and_state_path(self) -> None:
        with mock.patch.dict(os.environ, {daemon_client.ENV_PIPE_NAME: "env-pipe-name"}):
            self.assertEqual(daemon_client.resolve_pipe_name(), "env-pipe-name")
            self.assertEqual(daemon_client.resolve_pipe_name("argument-pipe-name"), "argument-pipe-name")
        with mock.patch.dict(os.environ, {}, clear=False):
            os.environ.pop(daemon_client.ENV_PIPE_NAME, None)
            self.assertEqual(daemon_client.resolve_pipe_name("argument-pipe-name"), "argument-pipe-name")
        self.assertEqual(
            daemon_client.state_file_path("unit-pipe"),
            Path(tempfile.gettempdir()) / "unit-pipe.state.json",
        )

    def test_send_request_retries_busy_and_transient_connect_errors(self) -> None:
        _FakePipe.instances.clear()
        attempts: List[str] = []

        def fake_open(path: str, mode: str, buffering: int = 0) -> _FakePipe:
            attempts.append(path)
            if len(attempts) == 1:
                raise PermissionError(13, "pipe busy")
            if len(attempts) == 2:
                raise _PipeBusyError(231, "all pipe instances are busy")
            return _FakePipe(b'{"ok":true,"action":"ping"}\n')

        with mock.patch("builtins.open", side_effect=fake_open), mock.patch("time.sleep") as sleep_mock:
            response = daemon_client.send_request("unit-pipe", {"action": "ping"}, timeout=2.0)

        self.assertTrue(response["ok"])
        self.assertEqual(len(attempts), 3)
        self.assertGreaterEqual(sleep_mock.call_count, 2)
        self.assertEqual(
            _FakePipe.instances[-1].written,
            b'{"action":"ping"}\n',
        )

    def test_fill_batch_exit_codes_0_1_2(self) -> None:
        with mock.patch.object(daemon_client, "_is_windows", return_value=True):
            with mock.patch.object(
                daemon_client,
                "send_request",
                return_value={"ok": True, "action": "fill-batch", "elapsedMs": 1, "results": [{"ok": True}]},
            ):
                code, payload = daemon_client.run_fill_batch("manifest.json", pipe_name="unit-pipe")
            self.assertEqual(code, 0)
            self.assertTrue(payload["ok"])

            with mock.patch.object(
                daemon_client,
                "send_request",
                return_value={
                    "ok": False,
                    "action": "fill-batch",
                    "elapsedMs": 1,
                    "results": [{"ok": False, "error": "bad workbook"}],
                },
            ):
                code, payload = daemon_client.run_fill_batch("manifest.json", pipe_name="unit-pipe")
            self.assertEqual(code, 1)
            self.assertFalse(payload["ok"])
            self.assertEqual(payload["results"][0]["error"], "bad workbook")

            with mock.patch.object(
                daemon_client,
                "send_request",
                side_effect=daemon_client.DaemonUnavailable("daemon down"),
            ):
                code, payload = daemon_client.run_fill_batch("manifest.json", pipe_name="unit-pipe")
            self.assertEqual(code, 2)
            self.assertFalse(payload["ok"])
            self.assertTrue(payload["daemonUnavailable"])
            self.assertEqual(payload["action"], "fill-batch")
            self.assertIn("daemon down", payload["error"])

            with mock.patch.object(
                daemon_client,
                "send_request",
                return_value={
                    "ok": False,
                    "action": "fill-batch",
                    "elapsedMs": 1,
                    "results": [],
                    "comDisconnected": True,
                    "error": "Excel COM 已断开。",
                },
            ):
                code, payload = daemon_client.run_fill_batch("manifest.json", pipe_name="unit-pipe")
            self.assertEqual(code, 2)
            self.assertTrue(payload["daemonUnavailable"])
            self.assertTrue(payload["comDisconnected"])

    def test_recalc_and_recalc_batch_exit_codes_and_request_payload(self) -> None:
        ok_payload = {"ok": True, "elapsedMs": 2, "results": [{"ok": True}]}
        bad_payload = {"ok": False, "elapsedMs": 2, "results": [{"ok": False, "error": "bad"}]}
        with mock.patch.object(daemon_client, "_is_windows", return_value=True):
            captured: List[Dict[str, Any]] = []

            def capture_send(pipe_name: str, request: Dict[str, Any], timeout: float = 0) -> Dict[str, Any]:
                captured.append(request)
                return dict(ok_payload, action=request["action"])

            with mock.patch.object(daemon_client, "send_request", side_effect=capture_send):
                code, payload = daemon_client.run_recalc(
                    "book.xlsx",
                    "out.xlsx",
                    skip_formula_audit=True,
                    pipe_name="unit-pipe",
                )
            self.assertEqual(code, 0)
            self.assertEqual(captured[-1]["action"], "recalc")
            self.assertEqual(captured[-1]["outputPath"], str(Path("out.xlsx").resolve()))
            self.assertTrue(captured[-1]["skipFormulaAudit"])

            with mock.patch.object(
                daemon_client,
                "send_request",
                return_value=dict(bad_payload, action="recalc"),
            ):
                code, _ = daemon_client.run_recalc("book.xlsx", pipe_name="unit-pipe")
            self.assertEqual(code, 1)

            with mock.patch.object(
                daemon_client,
                "send_request",
                side_effect=daemon_client.DaemonUnavailable("busy"),
            ):
                code, payload = daemon_client.run_recalc("book.xlsx", pipe_name="unit-pipe")
            self.assertEqual(code, 2)
            self.assertTrue(payload["daemonUnavailable"])

            with mock.patch.object(daemon_client, "send_request", side_effect=capture_send):
                code, _ = daemon_client.run_recalc_batch(
                    "manifest.json",
                    skip_formula_audit=True,
                    pipe_name="unit-pipe",
                )
            self.assertEqual(code, 0)
            self.assertEqual(captured[-1]["action"], "recalc-batch")
            self.assertTrue(captured[-1]["skipFormulaAudit"])

            with mock.patch.object(
                daemon_client,
                "send_request",
                return_value=dict(bad_payload, action="recalc-batch"),
            ):
                code, _ = daemon_client.run_recalc_batch("manifest.json", pipe_name="unit-pipe")
            self.assertEqual(code, 1)

            with mock.patch.object(
                daemon_client,
                "send_request",
                side_effect=daemon_client.DaemonUnavailable("busy"),
            ):
                code, payload = daemon_client.run_recalc_batch("manifest.json", pipe_name="unit-pipe")
            self.assertEqual(code, 2)
            self.assertTrue(payload["daemonUnavailable"])

    def test_auto_start_failure_and_non_windows_return_2(self) -> None:
        with mock.patch.object(daemon_client, "_is_windows", return_value=True):
            with mock.patch.object(
                daemon_client,
                "start_daemon",
                return_value={"ok": False, "error": "cannot start"},
            ), mock.patch.object(daemon_client, "send_request") as send_mock:
                code, payload = daemon_client.run_fill_batch(
                    "manifest.json", auto_start=True, pipe_name="unit-pipe"
                )
            self.assertEqual(code, 2)
            self.assertTrue(payload["daemonUnavailable"])
            self.assertIn("cannot start", payload["error"])
            send_mock.assert_not_called()

        with mock.patch.object(daemon_client, "_is_windows", return_value=False):
            code, payload = daemon_client.run_recalc("book.xlsx", pipe_name="unit-pipe")
        self.assertEqual(code, 2)
        self.assertTrue(payload["daemonUnavailable"])

    def test_status_ping_stop_are_idempotent_when_stopped(self) -> None:
        with mock.patch.object(daemon_client, "_safe_request", return_value=None):
            status = daemon_client.get_status("unit-pipe")
            self.assertTrue(status["ok"])
            self.assertEqual(status["action"], "status")
            self.assertFalse(status["running"])
            self.assertEqual(status["pipeName"], "unit-pipe")
            for key in ("pid", "excelPid", "jobsCompleted", "idleTimeoutSeconds", "uptimeSeconds"):
                self.assertIn(key, status)

            ping = daemon_client.ping_daemon("unit-pipe")
            self.assertFalse(ping["ok"])
            self.assertFalse(ping["running"])
            self.assertEqual(ping["action"], "ping")

            stop = daemon_client.stop_daemon("unit-pipe")
            self.assertTrue(stop["ok"])
            self.assertFalse(stop["wasRunning"])
            self.assertTrue(stop["stopped"])

    def test_stop_waits_for_running_pids_and_state_removal(self) -> None:
        stop_response = {
            "ok": True,
            "action": "stop",
            "stopped": True,
            "pid": 1111,
            "excelPid": 2222,
            "jobsCompleted": 3,
        }
        missing_state = Path(tempfile.gettempdir()) / f"unit-{uuid.uuid4().hex}.state.json"
        with mock.patch.object(daemon_client, "_safe_request", return_value=stop_response):
            with mock.patch.object(daemon_client, "_pid_alive", return_value=False):
                with mock.patch.object(daemon_client, "state_file_path", return_value=missing_state):
                    result = daemon_client.stop_daemon("unit-pipe", timeout=1.0)
        self.assertTrue(result["ok"])
        self.assertTrue(result["wasRunning"])
        self.assertTrue(result["stopped"])
        self.assertEqual(result["pid"], 1111)
        self.assertEqual(result["excelPid"], 2222)
        self.assertEqual(result["jobsCompleted"], 3)

    def test_start_reuses_running_daemon_without_spawning(self) -> None:
        status_response = {
            "ok": True,
            "action": "status",
            "running": True,
            "pid": 100,
            "excelPid": 200,
            "jobsCompleted": 4,
            "idleTimeoutSeconds": 60,
            "uptimeSeconds": 9,
        }
        with mock.patch.object(daemon_client, "_safe_request", return_value=status_response):
            with mock.patch.object(daemon_client.subprocess, "Popen") as popen_mock:
                result = daemon_client.start_daemon(pipe_name="unit-pipe")
        self.assertTrue(result["ok"])
        self.assertFalse(result["startedNew"])
        self.assertTrue(result["running"])
        self.assertEqual(result["pid"], 100)
        self.assertEqual(result["excelPid"], 200)
        popen_mock.assert_not_called()


class TestAuditVerifyDaemonOptIn(unittest.TestCase):
    def test_excel_daemon_flag_parsing(self) -> None:
        for value in ("1", "true", "TRUE", "Yes", "on", "ON"):
            with mock.patch.dict(os.environ, {"WORKPAPER_EXCEL_DAEMON": value}):
                self.assertTrue(audit_verify._excel_daemon_enabled(), value)
        for value in ("", "0", "false", "no", "off", "   "):
            with mock.patch.dict(os.environ, {"WORKPAPER_EXCEL_DAEMON": value}):
                self.assertFalse(audit_verify._excel_daemon_enabled(), repr(value))
        with mock.patch.dict(os.environ, {}, clear=False):
            os.environ.pop("WORKPAPER_EXCEL_DAEMON", None)
            self.assertFalse(audit_verify._excel_daemon_enabled())

    def _completed_process(self) -> subprocess.CompletedProcess[str]:
        return subprocess.CompletedProcess(
            args=["powershell"],
            returncode=0,
            stdout='{"ok": true, "results": []}',
            stderr="",
        )

    def test_recalc_uses_daemon_without_oneshot_when_enabled(self) -> None:
        fake_client = mock.Mock()
        fake_client.run_recalc.return_value = (0, {"ok": True, "action": "recalc", "results": []})
        with mock.patch.dict(os.environ, {"WORKPAPER_EXCEL_DAEMON": "1"}):
            with mock.patch.object(
                audit_verify, "_load_excel_daemon_client", return_value=fake_client
            ), mock.patch("subprocess.run") as run_mock:
                ok, message = audit_verify._recalc_with_excel(Path("dummy.xlsx"))
        self.assertTrue(ok)
        self.assertEqual(message, "ok")
        fake_client.run_recalc.assert_called_once()
        run_mock.assert_not_called()

    def test_recalc_falls_back_when_daemon_unavailable_or_raises(self) -> None:
        for effect in (
            (2, {"ok": False, "action": "recalc", "daemonUnavailable": True, "error": "down"}),
            RuntimeError("daemon exploded"),
        ):
            fake_client = mock.Mock()
            if isinstance(effect, Exception):
                fake_client.run_recalc.side_effect = effect
            else:
                fake_client.run_recalc.return_value = effect
            with mock.patch.dict(os.environ, {"WORKPAPER_EXCEL_DAEMON": "1"}):
                with mock.patch.object(
                    audit_verify, "_load_excel_daemon_client", return_value=fake_client
                ), mock.patch("subprocess.run", return_value=self._completed_process()) as run_mock:
                    ok, message = audit_verify._recalc_with_excel(Path("dummy.xlsx"))
            self.assertTrue(ok, effect)
            self.assertEqual(message, "ok")
            run_mock.assert_called_once()

    def test_recalc_returns_failure_without_fallback_on_exit_1(self) -> None:
        fake_client = mock.Mock()
        fake_client.run_recalc.return_value = (
            1,
            {"ok": False, "action": "recalc", "results": [{"ok": False, "error": "bad workbook"}]},
        )
        with mock.patch.dict(os.environ, {"WORKPAPER_EXCEL_DAEMON": "1"}):
            with mock.patch.object(
                audit_verify, "_load_excel_daemon_client", return_value=fake_client
            ), mock.patch("subprocess.run") as run_mock:
                ok, message = audit_verify._recalc_with_excel(Path("dummy.xlsx"))
        self.assertFalse(ok)
        self.assertIn("bad workbook", message)
        run_mock.assert_not_called()

    def test_recalc_without_env_never_imports_or_calls_daemon(self) -> None:
        with mock.patch.dict(os.environ, {}, clear=False):
            os.environ.pop("WORKPAPER_EXCEL_DAEMON", None)
            with mock.patch.object(audit_verify, "_load_excel_daemon_client") as load_mock:
                with mock.patch("subprocess.run", return_value=self._completed_process()) as run_mock:
                    ok, message = audit_verify._recalc_with_excel(Path("dummy.xlsx"))
        self.assertTrue(ok)
        self.assertEqual(message, "ok")
        load_mock.assert_not_called()
        run_mock.assert_called_once()

    def test_recalc_batch_uses_daemon_and_falls_back(self) -> None:
        paths = [Path("one.xlsx"), Path("two.xlsx")]
        fake_client = mock.Mock()
        fake_client.run_recalc_batch_paths.return_value = (
            0,
            {"ok": True, "action": "recalc-batch", "results": []},
        )
        with mock.patch.dict(os.environ, {"WORKPAPER_EXCEL_DAEMON": "1"}):
            with mock.patch.object(
                audit_verify, "_load_excel_daemon_client", return_value=fake_client
            ), mock.patch("subprocess.run") as run_mock:
                ok, message = audit_verify._recalc_batch_with_excel(paths, skip_audit=True)
        self.assertTrue(ok)
        self.assertEqual(message, "ok")
        fake_client.run_recalc_batch_paths.assert_called_once()
        run_mock.assert_not_called()

        fake_client.run_recalc_batch_paths.return_value = (
            2,
            {"ok": False, "action": "recalc-batch", "daemonUnavailable": True, "error": "down"},
        )
        with mock.patch.dict(os.environ, {"WORKPAPER_EXCEL_DAEMON": "1"}):
            with mock.patch.object(
                audit_verify, "_load_excel_daemon_client", return_value=fake_client
            ), mock.patch("subprocess.run", return_value=self._completed_process()) as run_mock:
                ok, message = audit_verify._recalc_batch_with_excel(paths, skip_audit=True)
        self.assertTrue(ok)
        self.assertEqual(message, "ok")
        run_mock.assert_called_once()
        command = run_mock.call_args.args[0]
        self.assertIn("recalc-batch", command)
        self.assertIn("-SkipFormulaAudit", command)

        fake_client.run_recalc_batch_paths.return_value = (
            1,
            {"ok": False, "action": "recalc-batch", "results": [{"ok": False, "error": "bad"}]},
        )
        with mock.patch.dict(os.environ, {"WORKPAPER_EXCEL_DAEMON": "1"}):
            with mock.patch.object(
                audit_verify, "_load_excel_daemon_client", return_value=fake_client
            ), mock.patch("subprocess.run") as run_mock:
                ok, _ = audit_verify._recalc_batch_with_excel(paths, skip_audit=True)
        self.assertFalse(ok)
        run_mock.assert_not_called()


class TestExcelDaemonIntegration(unittest.TestCase):
    @unittest.skipUnless(_excel_available(), "本机未安装桌面 Excel")
    def test_lifecycle_hot_runs_match_oneshot_and_cleanup(self) -> None:
        pipe = _unique_pipe()
        state_path = daemon_client.state_file_path(pipe)
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.xlsx"
            _make_template(template)

            oneshot_manifest = root / "oneshot.json"
            oneshot_output = root / "oneshot.xlsx"
            _make_fill_manifest(oneshot_manifest, template, oneshot_output)
            oneshot_start = time.perf_counter()
            oneshot_code, oneshot_payload = _run_batch_fill(oneshot_manifest)
            oneshot_wall = time.perf_counter() - oneshot_start
            self.assertEqual(oneshot_code, 0, oneshot_payload)
            self.assertTrue(oneshot_payload["ok"])

            try:
                started = daemon_client.start_daemon(idle_timeout=120, pipe_name=pipe)
                self.assertTrue(started.get("ok"), started)
                self.assertTrue(started.get("startedNew"))
                self.assertTrue(started.get("running"))
                daemon_pid = started["pid"]
                excel_pid = started["excelPid"]
                self.assertTrue(daemon_client._pid_alive(daemon_pid))
                self.assertTrue(daemon_client._pid_alive(excel_pid))
                self.assertTrue(state_path.exists())

                status = daemon_client.get_status(pipe_name=pipe)
                self.assertTrue(status["ok"])
                self.assertTrue(status["running"])
                self.assertEqual(status["pipeName"], pipe)
                self.assertEqual(status["pid"], daemon_pid)
                self.assertEqual(status["excelPid"], excel_pid)
                ping = daemon_client.ping_daemon(pipe_name=pipe)
                self.assertTrue(ping["ok"])
                self.assertEqual(ping["pid"], daemon_pid)

                hot_times: List[float] = []
                for index in (1, 2):
                    manifest = root / f"hot{index}.json"
                    output = root / f"hot{index}.xlsx"
                    _make_fill_manifest(manifest, template, output)
                    hot_start = time.perf_counter()
                    code, payload = daemon_client.run_fill_batch(
                        manifest, pipe_name=pipe, timeout=120
                    )
                    hot_times.append(time.perf_counter() - hot_start)
                    self.assertEqual(code, 0, payload)
                    self.assertTrue(payload["ok"])
                    self.assertTrue(payload.get("viaDaemon"))
                    self.assertEqual(payload.get("daemonPid"), daemon_pid)
                    self.assertEqual(payload.get("excelPid"), excel_pid)
                    self.assertIsInstance(payload["results"], list)
                    self.assertEqual(len(payload["results"]), 1)
                    self.assertEqual(
                        _comparable_result(payload["results"][0]),
                        _comparable_result(oneshot_payload["results"][0]),
                    )
                    self.assertEqual(
                        _workbook_snapshot(output),
                        _workbook_snapshot(oneshot_output),
                    )

                # 第二次热执行应明显快于第一次（第一次含 Excel/COM 首次预热），且远快于一次性冷启动。
                self.assertLess(hot_times[1], hot_times[0])
                self.assertLess(hot_times[1], oneshot_wall)

                failure_template = root / "failure_template.xlsx"
                _make_template(failure_template, with_error=True)
                failure_manifest = root / "failure.json"
                _make_fill_manifest(
                    failure_manifest, failure_template, root / "failure_output.xlsx"
                )
                failure_code, failure_payload = daemon_client.run_fill_batch(
                    failure_manifest, pipe_name=pipe, timeout=120
                )
                self.assertEqual(failure_code, 1, failure_payload)
                self.assertFalse(failure_payload["ok"])
                self.assertTrue(failure_payload.get("viaDaemon"))
                self.assertEqual(len(failure_payload["results"]), 1)
                self.assertFalse(failure_payload["results"][0]["ok"])
                self.assertGreater(failure_payload["results"][0]["errorCount"], 0)
                self.assertTrue(
                    daemon_client.ping_daemon(pipe_name=pipe)["ok"],
                    "工作簿公式错误不得导致守护进程退出",
                )

                stopped = daemon_client.stop_daemon(pipe_name=pipe, timeout=30)
                self.assertTrue(stopped["ok"], stopped)
                self.assertTrue(stopped["wasRunning"])
                self.assertTrue(stopped["stopped"])
                self.assertEqual(stopped["pid"], daemon_pid)
                self.assertEqual(stopped["excelPid"], excel_pid)
                self.assertFalse(daemon_client._pid_alive(daemon_pid))
                self.assertFalse(daemon_client._pid_alive(excel_pid))
                self.assertFalse(state_path.exists())
                second_stop = daemon_client.stop_daemon(pipe_name=pipe, timeout=10)
                self.assertTrue(second_stop["ok"])
                self.assertFalse(second_stop["wasRunning"])
                self.assertTrue(second_stop["stopped"])
            finally:
                daemon_client.stop_daemon(pipe_name=pipe, timeout=15)

    @unittest.skipUnless(_excel_available(), "本机未安装桌面 Excel")
    def test_start_cli_does_not_block_parent_capture(self) -> None:
        pipe = _unique_pipe()
        try:
            started_at = time.perf_counter()
            proc = _run_client(
                ["start", "--pipe-name", pipe, "--idle-timeout", "60"],
                timeout=30,
            )
            elapsed = time.perf_counter() - started_at
            self.assertEqual(proc.returncode, 0, f"{proc.stdout}\n{proc.stderr}")
            payload = _parse_json(proc)
            self.assertTrue(payload["ok"])
            self.assertTrue(payload["startedNew"])
            self.assertTrue(daemon_client._pid_alive(payload["pid"]))
            self.assertLess(elapsed, 30.0)

            stopped = daemon_client.stop_daemon(pipe_name=pipe, timeout=30)
            self.assertTrue(stopped["ok"], stopped)
            self.assertTrue(stopped["stopped"])
        finally:
            daemon_client.stop_daemon(pipe_name=pipe, timeout=15)

    @unittest.skipUnless(_excel_available(), "本机未安装桌面 Excel")
    def test_idle_timeout_auto_exit_and_state_cleanup(self) -> None:
        pipe = _unique_pipe()
        state_path = daemon_client.state_file_path(pipe)
        try:
            started = daemon_client.start_daemon(idle_timeout=3, pipe_name=pipe)
            self.assertTrue(started.get("ok"), started)
            daemon_pid = started["pid"]
            excel_pid = started["excelPid"]
            self.assertTrue(state_path.exists())

            idle_started = time.monotonic()
            deadline = idle_started + 15.0
            while time.monotonic() < deadline:
                if (
                    not daemon_client._pid_alive(daemon_pid)
                    and not daemon_client._pid_alive(excel_pid)
                    and not state_path.exists()
                ):
                    break
                time.sleep(0.2)
            elapsed = time.monotonic() - idle_started
            self.assertFalse(daemon_client._pid_alive(daemon_pid), "守护进程未在空闲后退出")
            self.assertFalse(daemon_client._pid_alive(excel_pid), "Excel 未在空闲后退出")
            self.assertFalse(state_path.exists(), "state 文件未清理")
            self.assertLess(elapsed, 12.0)
            self.assertFalse(daemon_client.ping_daemon(pipe_name=pipe)["ok"])
        finally:
            daemon_client.stop_daemon(pipe_name=pipe, timeout=10)

    @unittest.skipUnless(_excel_available(), "本机未安装桌面 Excel")
    def test_daemon_recalc_actions_and_skip_formula_audit(self) -> None:
        pipe = _unique_pipe()
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            workbook = root / "recalc.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "表1"
            ws["A1"] = 2
            ws["A2"] = 3
            ws["A3"] = "=A1+A2"
            wb.save(workbook)
            second_workbook = root / "recalc2.xlsx"
            shutil.copyfile(workbook, second_workbook)
            try:
                started = daemon_client.start_daemon(idle_timeout=120, pipe_name=pipe)
                self.assertTrue(started.get("ok"), started)

                code, payload = daemon_client.run_recalc(
                    workbook, pipe_name=pipe, timeout=120
                )
                self.assertEqual(code, 0, payload)
                self.assertTrue(payload["ok"])
                self.assertEqual(payload["action"], "recalc")
                self.assertTrue(payload.get("viaDaemon"))
                self.assertEqual(len(payload["results"]), 1)
                item = payload["results"][0]
                self.assertTrue(item["ok"])
                self.assertEqual(item["formulaCount"], 1)
                recalculated = openpyxl.load_workbook(workbook, data_only=True)
                try:
                    self.assertEqual(float(recalculated["表1"]["A3"].value), 5.0)
                finally:
                    recalculated.close()

                manifest = root / "recalc_manifest.json"
                manifest.write_text(
                    json.dumps(
                        {
                            "workbooks": [
                                {"workbookPath": str(workbook), "outputPath": str(root / "out.xlsx")},
                                str(second_workbook),
                            ]
                        },
                        ensure_ascii=False,
                    ),
                    encoding="utf-8",
                )
                batch_code, batch_payload = daemon_client.run_recalc_batch(
                    manifest,
                    skip_formula_audit=True,
                    pipe_name=pipe,
                    timeout=120,
                )
                self.assertEqual(batch_code, 0, batch_payload)
                self.assertTrue(batch_payload["ok"])
                self.assertEqual(batch_payload["action"], "recalc-batch")
                self.assertEqual(len(batch_payload["results"]), 2)
                for entry in batch_payload["results"]:
                    self.assertTrue(entry["ok"])
                    self.assertEqual(entry["formulaCount"], -1)
                    self.assertEqual(entry["errorCount"], 0)

                stopped = daemon_client.stop_daemon(pipe_name=pipe, timeout=30)
                self.assertTrue(stopped["ok"], stopped)
                self.assertTrue(stopped["stopped"])
            finally:
                daemon_client.stop_daemon(pipe_name=pipe, timeout=15)


if __name__ == "__main__":
    unittest.main(verbosity=2)
