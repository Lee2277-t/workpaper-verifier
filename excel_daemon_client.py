#!/usr/bin/env python3
"""workpaper-verifier Excel COM 守护进程客户端（纯 Python 3.11 标准库）。

守护进程按需常驻、严格单线程串行执行工作簿填写/重算；默认关闭，
仅由调用方显式启动或由 audit_verify.py 在 WORKPAPER_EXCEL_DAEMON=1 时使用。
本模块不依赖任何第三方 Python 包。
"""

from __future__ import annotations

import argparse
import ctypes
import errno
import getpass
import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

REPO_DIR = Path(__file__).resolve().parent
DAEMON_SCRIPT = REPO_DIR / "excel_daemon.ps1"
EXCEL_BATCH_SCRIPT = REPO_DIR / "excel_batch.ps1"

ENV_PIPE_NAME = "WORKPAPER_EXCEL_DAEMON_PIPE"
ERROR_PIPE_BUSY = 231
DEFAULT_REQUEST_TIMEOUT = 600.0
PING_TIMEOUT = 1.0
DEFAULT_START_TIMEOUT = 30.0
DEFAULT_STOP_TIMEOUT = 30.0
RETRY_DELAYS = (0.02, 0.05, 0.10)
CONNECT_ABSENT_GRACE = 1.0
DETACHED_FLAGS = (
    getattr(subprocess, "DETACHED_PROCESS", 0)
    | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    | getattr(subprocess, "CREATE_NO_WINDOW", 0)
)
HIDDEN_FLAGS = (
    getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    | getattr(subprocess, "CREATE_NO_WINDOW", 0)
)


class DaemonError(Exception):
    """守护进程客户端基础异常。"""


class DaemonUnavailable(DaemonError):
    """守护进程不可用或传输失败（上层可据此回退一次性调用）。"""


def default_pipe_name() -> str:
    """生成确定性的默认管道名：wqf-excel-daemon-<12位hex>。"""
    try:
        user = getpass.getuser()
    except Exception:
        user = os.environ.get("USERNAME") or os.environ.get("USER") or ""
    try:
        repo_path = str(REPO_DIR.resolve())
    except OSError:
        repo_path = str(REPO_DIR.absolute())
    repo_path = os.path.normcase(os.path.normpath(repo_path))
    material = (user + repo_path).encode("utf-8")
    digest = hashlib.sha256(material).hexdigest()[:12]
    return "wqf-excel-daemon-" + digest


def resolve_pipe_name(pipe_name: Optional[str] = None) -> str:
    if pipe_name is not None and str(pipe_name).strip():
        return str(pipe_name).strip()
    env_name = os.environ.get(ENV_PIPE_NAME, "").strip()
    if env_name:
        return env_name
    return default_pipe_name()


def state_file_path(pipe_name: Optional[str] = None) -> Path:
    name = resolve_pipe_name(pipe_name)
    return Path(tempfile.gettempdir()) / f"{name}.state.json"


def _pipe_path(pipe_name: str) -> str:
    return "\\\\.\\pipe\\" + pipe_name


def _is_windows() -> bool:
    return os.name == "nt"


def _is_retryable_connect_error(exc: OSError) -> bool:
    if isinstance(exc, (FileNotFoundError, PermissionError)):
        return True
    winerror = getattr(exc, "winerror", None)
    if winerror in (ERROR_PIPE_BUSY, 87):
        return True
    return getattr(exc, "errno", None) == errno.EINVAL


def send_request(
    pipe_name: str,
    payload: Dict[str, Any],
    timeout: float = DEFAULT_REQUEST_TIMEOUT,
) -> Dict[str, Any]:
    """向命名管道发送单行 UTF-8 JSON 并读取单行响应。"""
    path = _pipe_path(pipe_name)
    raw = (json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n").encode("utf-8")
    total_timeout = max(0.1, float(timeout))
    connect_started = time.monotonic()
    deadline = connect_started + total_timeout
    attempt = 0

    while True:
        try:
            stream = open(path, "r+b", buffering=0)
        except OSError as exc:
            now = time.monotonic()
            transient_absent = isinstance(exc, FileNotFoundError) or getattr(exc, "errno", None) == errno.EINVAL
            if transient_absent:
                retryable_until = min(deadline, connect_started + CONNECT_ABSENT_GRACE)
            else:
                retryable_until = deadline
            if _is_retryable_connect_error(exc) and now < retryable_until:
                delay = RETRY_DELAYS[min(attempt, len(RETRY_DELAYS) - 1)]
                attempt += 1
                time.sleep(min(delay, max(0.0, retryable_until - time.monotonic())))
                continue
            raise DaemonUnavailable(f"无法连接 Excel 守护进程管道 {pipe_name}：{exc}") from exc

        try:
            with stream:
                stream.write(raw)
                buf = bytearray()
                while True:
                    chunk = stream.read(65536)
                    if not chunk:
                        break
                    buf.extend(chunk)
                    if b"\n" in chunk:
                        break
                if not buf:
                    raise DaemonUnavailable("Excel 守护进程关闭了连接且未返回响应。")
                line = bytes(buf).split(b"\n", 1)[0].decode("utf-8", errors="replace").strip()
                if not line:
                    raise DaemonUnavailable("Excel 守护进程返回了空响应。")
                try:
                    data = json.loads(line)
                except json.JSONDecodeError as exc:
                    raise DaemonUnavailable(f"Excel 守护进程返回了非法 JSON：{exc}") from exc
                if not isinstance(data, dict):
                    raise DaemonUnavailable("Excel 守护进程响应不是 JSON 对象。")
                return data
        except DaemonUnavailable:
            raise
        except OSError as exc:
            raise DaemonUnavailable(f"与 Excel 守护进程通信失败：{exc}") from exc


def _safe_request(
    pipe_name: str,
    payload: Dict[str, Any],
    timeout: float,
) -> Optional[Dict[str, Any]]:
    try:
        return send_request(pipe_name, payload, timeout=timeout)
    except DaemonUnavailable:
        return None


def _safe_ping(pipe_name: str, timeout: float = PING_TIMEOUT) -> Optional[Dict[str, Any]]:
    resp = _safe_request(pipe_name, {"action": "ping"}, timeout=timeout)
    if resp is None or not resp.get("ok"):
        return None
    return resp


def ping_daemon(pipe_name: Optional[str] = None, timeout: float = PING_TIMEOUT) -> Dict[str, Any]:
    name = resolve_pipe_name(pipe_name)
    resp = _safe_ping(name, timeout=timeout)
    if resp is not None:
        out = dict(resp)
        out.setdefault("running", True)
        out.setdefault("pipeName", name)
        return out
    return {
        "ok": False,
        "action": "ping",
        "running": False,
        "pipeName": name,
        "error": "Excel 守护进程未运行。",
    }


def get_status(pipe_name: Optional[str] = None, timeout: float = PING_TIMEOUT) -> Dict[str, Any]:
    name = resolve_pipe_name(pipe_name)
    resp = _safe_request(name, {"action": "status"}, timeout=timeout)
    if resp is not None and resp.get("ok"):
        return resp
    return {
        "ok": True,
        "action": "status",
        "running": False,
        "pipeName": name,
        "pid": None,
        "excelPid": None,
        "jobsCompleted": 0,
        "idleTimeoutSeconds": None,
        "uptimeSeconds": 0,
    }


def _pid_alive(pid: Any) -> bool:
    if pid is None:
        return False
    try:
        pid_int = int(pid)
    except (TypeError, ValueError):
        return False
    if pid_int <= 0:
        return False
    if os.name != "nt":
        try:
            os.kill(pid_int, 0)
            return True
        except OSError:
            return False
    try:
        from ctypes import wintypes

        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        kernel32.OpenProcess.restype = wintypes.HANDLE
        kernel32.GetExitCodeProcess.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.DWORD)]
        kernel32.GetExitCodeProcess.restype = wintypes.BOOL
        kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
        kernel32.CloseHandle.restype = wintypes.BOOL

        process_query_limited_information = 0x1000
        still_active = 259
        handle = kernel32.OpenProcess(process_query_limited_information, False, pid_int)
        if not handle:
            return False
        try:
            code = wintypes.DWORD()
            if not kernel32.GetExitCodeProcess(handle, ctypes.byref(code)):
                return False
            return code.value == still_active
        finally:
            kernel32.CloseHandle(handle)
    except Exception:
        return False


def _resolve_powershell(powershell: Optional[str]) -> str:
    if powershell:
        return str(powershell)
    for candidate in ("powershell.exe", "powershell"):
        found = shutil.which(candidate)
        if found:
            return found
    return "powershell.exe"


def start_daemon(
    idle_timeout: int = 180,
    pipe_name: Optional[str] = None,
    powershell: Optional[str] = None,
    wait_timeout: float = DEFAULT_START_TIMEOUT,
) -> Dict[str, Any]:
    name = resolve_pipe_name(pipe_name)
    existing = _safe_request(name, {"action": "status"}, timeout=min(0.5, PING_TIMEOUT))
    if existing is not None and existing.get("ok"):
        return {
            "ok": True,
            "action": "start",
            "startedNew": False,
            "running": True,
            "pipeName": name,
            "pid": existing.get("pid"),
            "excelPid": existing.get("excelPid"),
            "jobsCompleted": existing.get("jobsCompleted", 0),
            "idleTimeoutSeconds": existing.get("idleTimeoutSeconds", idle_timeout),
            "uptimeSeconds": existing.get("uptimeSeconds", 0),
        }

    def failure(message: str) -> Dict[str, Any]:
        return {
            "ok": False,
            "action": "start",
            "startedNew": False,
            "running": False,
            "pipeName": name,
            "error": message,
        }

    if not _is_windows():
        return failure("Excel 守护进程仅支持 Windows。")
    if not DAEMON_SCRIPT.exists():
        return failure(f"找不到守护进程脚本：{DAEMON_SCRIPT}")

    try:
        idle_value = max(1, int(idle_timeout))
    except (TypeError, ValueError):
        idle_value = 180

    state_path = state_file_path(name)
    command = [
        _resolve_powershell(powershell),
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(DAEMON_SCRIPT),
        "-PipeName",
        name,
        "-IdleTimeoutSeconds",
        str(idle_value),
        "-StateFile",
        str(state_path),
    ]
    def spawn(flags: int) -> subprocess.Popen:
        return subprocess.Popen(
            command,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            close_fds=True,
            creationflags=flags,
        )

    # Windows PowerShell 5.1 may exit 0 without executing a detached script.
    primary, fallback = DETACHED_FLAGS, HIDDEN_FLAGS
    if Path(command[0]).name.lower() in ("powershell", "powershell.exe"):
        primary, fallback = HIDDEN_FLAGS, DETACHED_FLAGS
    try:
        proc = spawn(primary)
    except Exception as exc:
        return failure(f"无法启动 Excel 守护进程：{exc}")

    deadline = time.monotonic() + max(0.5, float(wait_timeout))
    last_error = ""
    while time.monotonic() < deadline:
        remaining = deadline - time.monotonic()
        resp = _safe_ping(name, timeout=min(0.5, max(0.1, remaining)))
        if resp is not None:
            # 守护进程已就绪并继续常驻；解除本地 Popen 对象对子进程的跟踪，
            # 避免父进程垃圾回收时输出 ResourceWarning（不等待、不阻塞）。
            proc.returncode = 0
            return {
                "ok": True,
                "action": "start",
                "startedNew": True,
                "running": True,
                "pipeName": name,
                "pid": resp.get("pid"),
                "excelPid": resp.get("excelPid"),
                "jobsCompleted": resp.get("jobsCompleted", 0),
                "idleTimeoutSeconds": resp.get("idleTimeoutSeconds", idle_value),
                "uptimeSeconds": resp.get("uptimeSeconds", 0),
            }
        rc = proc.poll()
        if rc is not None:
            if fallback is not None and rc == 0:
                try:
                    proc = spawn(fallback)
                    fallback = None
                    continue
                except Exception as exc:
                    last_error = f"无法启动 Excel 守护进程：{exc}"
                    break
            last_error = f"Excel 守护进程启动后立即退出（退出码 {rc}）。"
            break
        time.sleep(0.1)

    try:
        if proc.poll() is None:
            proc.terminate()
            proc.wait(timeout=5)
    except Exception:
        pass
    return failure(last_error or "启动 Excel 守护进程超时（未在限定时间内就绪）。")


def stop_daemon(pipe_name: Optional[str] = None, timeout: Optional[float] = None) -> Dict[str, Any]:
    name = resolve_pipe_name(pipe_name)
    wait_seconds = DEFAULT_STOP_TIMEOUT if timeout is None else float(timeout)
    resp = _safe_request(name, {"action": "stop"}, timeout=min(5.0, max(0.5, wait_seconds)))
    if resp is None or not resp.get("ok"):
        return {
            "ok": True,
            "action": "stop",
            "wasRunning": False,
            "stopped": True,
            "pipeName": name,
            "pid": None,
            "excelPid": None,
            "jobsCompleted": 0,
        }

    pid = resp.get("pid")
    excel_pid = resp.get("excelPid")
    jobs_completed = resp.get("jobsCompleted", 0)
    state_path = state_file_path(name)
    deadline = time.monotonic() + max(0.1, wait_seconds)
    confirmed = False
    while True:
        daemon_alive = _pid_alive(pid)
        excel_alive = _pid_alive(excel_pid)
        state_gone = not state_path.exists()
        if not daemon_alive and not excel_alive and state_gone:
            confirmed = True
            break
        if time.monotonic() >= deadline:
            break
        time.sleep(0.1)

    result = {
        "ok": confirmed,
        "action": "stop",
        "wasRunning": True,
        "stopped": confirmed,
        "pipeName": name,
        "pid": pid,
        "excelPid": excel_pid,
        "jobsCompleted": jobs_completed,
    }
    if not confirmed:
        result["error"] = "等待 Excel 守护进程/Excel 进程退出超时。"
    return result


def _absolute_path(path: Any) -> str:
    try:
        return str(Path(str(path)).expanduser().resolve())
    except OSError:
        return str(Path(str(path)).expanduser().absolute())


def _run_daemon_action(
    name: str,
    action: str,
    request: Dict[str, Any],
    *,
    auto_start: bool,
    idle_timeout: int,
    powershell: Optional[str],
    timeout: float,
) -> Tuple[int, Dict[str, Any]]:
    def unavailable(message: str) -> Tuple[int, Dict[str, Any]]:
        return 2, {
            "ok": False,
            "action": action,
            "daemonUnavailable": True,
            "error": message,
        }

    if not _is_windows():
        return unavailable("Excel 守护进程仅支持 Windows。")

    if auto_start:
        started = start_daemon(
            idle_timeout=idle_timeout,
            pipe_name=name,
            powershell=powershell,
        )
        if not started.get("ok"):
            return unavailable(str(started.get("error") or "Excel 守护进程启动失败。"))

    try:
        response = send_request(name, request, timeout=timeout)
    except DaemonUnavailable as exc:
        return unavailable(str(exc))
    except Exception as exc:  # 传输/协议层任何异常都按“不可用”处理，便于上层回退
        return unavailable(f"与 Excel 守护进程通信异常：{exc}")

    if response.get("daemonUnavailable") or response.get("comDisconnected"):
        out = dict(response)
        out["daemonUnavailable"] = True
        return 2, out
    results = response.get("results")
    if not isinstance(results, list):
        return unavailable(str(response.get("error") or "Excel 守护进程响应缺少 results 列表。"))
    return (0 if bool(response.get("ok")) else 1), response


def run_fill_batch(
    manifest: Any,
    *,
    auto_start: bool = False,
    idle_timeout: int = 180,
    pipe_name: Optional[str] = None,
    powershell: Optional[str] = None,
    timeout: float = DEFAULT_REQUEST_TIMEOUT,
) -> Tuple[int, Dict[str, Any]]:
    name = resolve_pipe_name(pipe_name)
    request = {"action": "fill-batch", "manifestPath": _absolute_path(manifest)}
    return _run_daemon_action(
        name,
        "fill-batch",
        request,
        auto_start=auto_start,
        idle_timeout=idle_timeout,
        powershell=powershell,
        timeout=timeout,
    )


def run_recalc(
    workbook: Any,
    output: Any = None,
    *,
    skip_formula_audit: bool = False,
    auto_start: bool = False,
    idle_timeout: int = 180,
    pipe_name: Optional[str] = None,
    powershell: Optional[str] = None,
    timeout: float = DEFAULT_REQUEST_TIMEOUT,
) -> Tuple[int, Dict[str, Any]]:
    name = resolve_pipe_name(pipe_name)
    request = {
        "action": "recalc",
        "workbookPath": _absolute_path(workbook),
        "outputPath": _absolute_path(output) if output else "",
        "skipFormulaAudit": bool(skip_formula_audit),
    }
    return _run_daemon_action(
        name,
        "recalc",
        request,
        auto_start=auto_start,
        idle_timeout=idle_timeout,
        powershell=powershell,
        timeout=timeout,
    )


def run_recalc_batch(
    manifest: Any,
    *,
    skip_formula_audit: bool = False,
    auto_start: bool = False,
    idle_timeout: int = 180,
    pipe_name: Optional[str] = None,
    powershell: Optional[str] = None,
    timeout: float = DEFAULT_REQUEST_TIMEOUT,
) -> Tuple[int, Dict[str, Any]]:
    name = resolve_pipe_name(pipe_name)
    request = {
        "action": "recalc-batch",
        "manifestPath": _absolute_path(manifest),
        "skipFormulaAudit": bool(skip_formula_audit),
    }
    return _run_daemon_action(
        name,
        "recalc-batch",
        request,
        auto_start=auto_start,
        idle_timeout=idle_timeout,
        powershell=powershell,
        timeout=timeout,
    )


def run_recalc_batch_paths(
    paths: List[Any],
    *,
    skip_formula_audit: bool = True,
    auto_start: bool = False,
    idle_timeout: int = 180,
    pipe_name: Optional[str] = None,
    powershell: Optional[str] = None,
    timeout: float = DEFAULT_REQUEST_TIMEOUT,
) -> Tuple[int, Dict[str, Any]]:
    """把路径列表写成临时 manifest 后调用 run_recalc_batch。"""
    if not paths:
        return 0, {"ok": True, "action": "recalc-batch", "elapsedMs": 0, "results": []}
    fd, manifest_name = tempfile.mkstemp(prefix="recalc_batch_", suffix=".json")
    manifest_path = Path(manifest_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(
                {"workbooks": [_absolute_path(path) for path in paths]},
                handle,
                ensure_ascii=False,
            )
        return run_recalc_batch(
            manifest_path,
            skip_formula_audit=skip_formula_audit,
            auto_start=auto_start,
            idle_timeout=idle_timeout,
            pipe_name=pipe_name,
            powershell=powershell,
            timeout=timeout,
        )
    finally:
        try:
            manifest_path.unlink(missing_ok=True)
        except OSError:
            pass


def _add_common_options(parser: argparse.ArgumentParser, *, with_idle_timeout: bool, with_powershell: bool) -> None:
    parser.add_argument("--pipe-name", default=None, help="命名管道名（默认使用确定性管道名或环境变量覆盖）")
    if with_idle_timeout:
        parser.add_argument("--idle-timeout", type=int, default=180, help="空闲自动退出秒数（默认 180，最小 1）")
    if with_powershell:
        parser.add_argument("--powershell", default=None, help="PowerShell 可执行文件路径（默认 powershell.exe）")


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="excel_daemon_client.py", description="workpaper-verifier Excel COM 守护进程客户端")
    subparsers = parser.add_subparsers(dest="command", required=True)

    start_parser = subparsers.add_parser("start", help="按需启动守护进程")
    _add_common_options(start_parser, with_idle_timeout=True, with_powershell=True)

    status_parser = subparsers.add_parser("status", help="查看守护进程状态")
    _add_common_options(status_parser, with_idle_timeout=False, with_powershell=False)

    ping_parser = subparsers.add_parser("ping", help="探测守护进程是否运行")
    _add_common_options(ping_parser, with_idle_timeout=False, with_powershell=False)

    stop_parser = subparsers.add_parser("stop", help="停止守护进程（幂等）")
    _add_common_options(stop_parser, with_idle_timeout=False, with_powershell=False)

    fill_parser = subparsers.add_parser("fill-batch", help="通过守护进程执行 fill-batch manifest")
    fill_parser.add_argument("--manifest", required=True, help="manifest JSON 路径")
    fill_parser.add_argument("--auto-start", action="store_true", help="守护进程未运行时自动启动")
    _add_common_options(fill_parser, with_idle_timeout=True, with_powershell=True)

    recalc_parser = subparsers.add_parser("recalc", help="通过守护进程执行单工作簿重算")
    recalc_parser.add_argument("--workbook", required=True, help="输入工作簿路径")
    recalc_parser.add_argument("--output", default=None, help="输出工作簿路径（可选）")
    recalc_parser.add_argument("--skip-formula-audit", action="store_true", help="跳过公式错误审计")
    recalc_parser.add_argument("--auto-start", action="store_true", help="守护进程未运行时自动启动")
    _add_common_options(recalc_parser, with_idle_timeout=True, with_powershell=True)

    recalc_batch_parser = subparsers.add_parser("recalc-batch", help="通过守护进程执行 recalc-batch manifest")
    recalc_batch_parser.add_argument("--manifest", required=True, help="manifest JSON 路径")
    recalc_batch_parser.add_argument("--skip-formula-audit", action="store_true", help="跳过公式错误审计")
    recalc_batch_parser.add_argument("--auto-start", action="store_true", help="守护进程未运行时自动启动")
    _add_common_options(recalc_batch_parser, with_idle_timeout=True, with_powershell=True)

    return parser


def _emit(payload: Dict[str, Any]) -> None:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False) + "\n")
    sys.stdout.flush()


def main(argv: Optional[List[str]] = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass
    args = _build_parser().parse_args(argv)

    if args.command == "start":
        result = start_daemon(idle_timeout=args.idle_timeout, pipe_name=args.pipe_name, powershell=args.powershell)
        _emit(result)
        return 0 if result.get("ok") else 1

    if args.command == "status":
        result = get_status(pipe_name=args.pipe_name)
        _emit(result)
        return 0

    if args.command == "ping":
        result = ping_daemon(pipe_name=args.pipe_name)
        _emit(result)
        return 0 if result.get("ok") else 1

    if args.command == "stop":
        result = stop_daemon(pipe_name=args.pipe_name)
        _emit(result)
        return 0 if result.get("ok") else 1

    if args.command == "fill-batch":
        code, result = run_fill_batch(
            args.manifest,
            auto_start=args.auto_start,
            idle_timeout=args.idle_timeout,
            pipe_name=args.pipe_name,
            powershell=args.powershell,
        )
        _emit(result)
        return code

    if args.command == "recalc":
        code, result = run_recalc(
            args.workbook,
            args.output,
            skip_formula_audit=args.skip_formula_audit,
            auto_start=args.auto_start,
            idle_timeout=args.idle_timeout,
            pipe_name=args.pipe_name,
            powershell=args.powershell,
        )
        _emit(result)
        return code

    if args.command == "recalc-batch":
        code, result = run_recalc_batch(
            args.manifest,
            skip_formula_audit=args.skip_formula_audit,
            auto_start=args.auto_start,
            idle_timeout=args.idle_timeout,
            pipe_name=args.pipe_name,
            powershell=args.powershell,
        )
        _emit(result)
        return code

    return 2


if __name__ == "__main__":
    raise SystemExit(main())
