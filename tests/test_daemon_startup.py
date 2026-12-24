"""start_daemon 隐藏启动、复用与回退的纯 mock 单测（不启动 Excel 或 PowerShell）。"""

from __future__ import annotations

import subprocess
import sys
import unittest
from pathlib import Path
from unittest import mock

TOOLS_DIR = Path(__file__).resolve().parent.parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import excel_daemon_client as client


class _FakePopen:
    def __init__(self, poll=None):
        self._poll = poll
        self.returncode = None

    def poll(self):
        if self._poll is not None:
            self._poll, rc = None, self._poll
            self.returncode = rc
        return self.returncode

    def terminate(self):
        pass

    def wait(self, timeout=None):
        return 0 if self.returncode is None else self.returncode


class TestStartDaemonStartup(unittest.TestCase):
    pipe = "wqf-excel-daemon-unit"

    def _start(self, spawn, ping=None, status=None):
        def request(name, payload, timeout=None):
            if payload.get("action") == "status":
                return status
            return ping() if ping else None

        with mock.patch.object(client, "_is_windows", return_value=True), \
             mock.patch.object(client.subprocess, "Popen", side_effect=spawn), \
             mock.patch.object(client, "_safe_request", side_effect=request):
            return client.start_daemon(
                pipe_name=self.pipe, powershell="powershell.exe", wait_timeout=2.0
            )

    def test_existing_session_reuses_without_spawning(self):
        spawn = mock.Mock()
        status = {"ok": True, "pid": 11, "excelPid": 22, "jobsCompleted": 3}
        result = self._start(spawn, status=status)
        self.assertTrue(result["ok"])
        self.assertFalse(result["startedNew"])
        self.assertEqual((result["pid"], result["excelPid"]), (11, 22))
        spawn.assert_not_called()

    def test_hidden_flags_spawn_once_and_ping(self):
        calls = []
        proc = _FakePopen()
        def spawn(*args, **kwargs):
            calls.append((args, kwargs))
            return proc
        ping = {"ok": True, "pid": 7, "excelPid": 8}
        result = self._start(spawn, ping=lambda: ping)
        self.assertTrue(result["ok"])
        self.assertTrue(result["startedNew"])
        self.assertEqual(result["pid"], 7)
        self.assertEqual(len(calls), 1)
        args, kwargs = calls[0]
        self.assertEqual(args[0][0], "powershell.exe")
        self.assertEqual(kwargs["creationflags"], client.HIDDEN_FLAGS)
        for stream in ("stdin", "stdout", "stderr"):
            self.assertEqual(kwargs[stream], subprocess.DEVNULL)
        self.assertTrue(kwargs["close_fds"])

    def test_zero_exit_falls_back_to_detached_once(self):
        calls = []
        procs = iter((_FakePopen(poll=0), _FakePopen(poll=None)))
        def spawn(*args, **kwargs):
            calls.append(kwargs["creationflags"])
            return next(procs)
        def ping():
            return {"ok": True, "pid": 5, "excelPid": 6} if len(calls) >= 2 else None
        result = self._start(spawn, ping=ping)
        self.assertTrue(result["ok"])
        self.assertTrue(result["startedNew"])
        self.assertEqual(calls, [client.HIDDEN_FLAGS, client.DETACHED_FLAGS])

    def test_detached_fallback_is_only_attempted_once(self):
        calls = []
        procs = iter((_FakePopen(poll=0), _FakePopen(poll=0)))
        def spawn(*args, **kwargs):
            calls.append(kwargs["creationflags"])
            return next(procs)
        result = self._start(spawn, ping=lambda: None)
        self.assertFalse(result["ok"])
        self.assertEqual(calls, [client.HIDDEN_FLAGS, client.DETACHED_FLAGS])

    def test_nonzero_exit_does_not_retry(self):
        calls = []
        def spawn(*args, **kwargs):
            calls.append(kwargs["creationflags"])
            return _FakePopen(poll=5)
        result = self._start(spawn, ping=lambda: None)
        self.assertFalse(result["ok"])
        self.assertEqual(calls, [client.HIDDEN_FLAGS])

    def test_spawn_error_returns_failure_without_retry(self):
        spawn = mock.Mock(side_effect=OSError("boom"))
        result = self._start(spawn, ping=lambda: None)
        self.assertFalse(result["ok"])
        self.assertFalse(result["startedNew"])
        self.assertIn("boom", result["error"])
        spawn.assert_called_once()


if __name__ == "__main__":
    unittest.main(verbosity=2)
