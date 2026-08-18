"""Phase 1 environment check for the Excel VBA AI Agent.

Read-only. Verifies that this machine can run the agent toolset:
Windows, Python 3.10+, pywin32, Excel (via COM), the Trust Center
AccessVBOM setting, and Git.

Usage:
    python tools/check_environment.py

Exit code 0 when every check passes, 1 otherwise.

Constraint 3 (Known Constraints, docs/guides/excel-agent-phase1-guide.md):
the Excel probe here creates exactly one COM instance and guarantees
Quit + release in a finally block, tracking the PID so an orphaned
EXCEL.EXE is detectable.
"""

from __future__ import annotations

# This package contains inspect.py, which shadows the stdlib `inspect` module
# whenever a script in tools/ is run directly -- Python puts the script's own
# directory first on sys.path, and stdlib modules (dataclasses among them)
# import `inspect` internally. Repoint that entry at the project root before
# importing anything else.
import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
if sys.path and os.path.abspath(sys.path[0] or os.getcwd()) == _HERE:
    sys.path[0] = os.path.dirname(_HERE)

import platform  # noqa: E402
import shutil  # noqa: E402
import subprocess  # noqa: E402
import time  # noqa: E402
from dataclasses import dataclass, field  # noqa: E402

MIN_PYTHON = (3, 10)

# Excel Quit() is asynchronous -- allow this long for the process to disappear
# before calling it an orphan.
PID_EXIT_TIMEOUT = 10.0

# File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings
TRUST_CENTER_INSTRUCTIONS = """
  Enable it manually in Excel (never do this programmatically):
    1. Excel -> File -> Options -> Trust Center
    2. Trust Center Settings... -> Macro Settings
    3. Tick "Trust access to the VBA project object model"
    4. OK, then restart Excel
  Re-run this script afterwards to confirm.
"""


@dataclass
class Result:
    name: str
    passed: bool
    detail: str
    fatal: bool = False
    notes: list[str] = field(default_factory=list)


def check_windows() -> Result:
    if sys.platform != "win32":
        return Result("Windows", False, f"platform is {sys.platform!r}, need win32", fatal=True)
    return Result("Windows", True, f"{platform.system()} {platform.release()} ({platform.version()})")


def check_python() -> Result:
    v = sys.version_info
    actual = f"{v.major}.{v.minor}.{v.micro}"
    ok = (v.major, v.minor) >= MIN_PYTHON
    detail = f"{actual} at {sys.executable}"
    if not ok:
        detail += f" -- need {MIN_PYTHON[0]}.{MIN_PYTHON[1]}+"
    return Result("Python 3.10+", ok, detail, fatal=not ok)


def check_pywin32() -> Result:
    try:
        import win32api
        import win32com.client  # noqa: F401
    except ImportError as exc:
        return Result(
            "pywin32",
            False,
            f"not importable ({exc}); install with: pip install pywin32",
            fatal=True,
        )
    try:
        info = win32api.GetFileVersionInfo(win32api.__file__, "\\")
        ms, ls = info["FileVersionMS"], info["FileVersionLS"]
        version = f"build {ms >> 16}.{ms & 0xFFFF}.{ls >> 16}.{ls & 0xFFFF}"
    except Exception:
        version = "version unknown"
    return Result("pywin32", True, f"importable ({version})")


def check_excel() -> Result:
    """Create and destroy one Excel COM instance to confirm Excel is installed.

    Constraint 3: single session, DisplayAlerts/Visible off, PID tracked,
    cleanup guaranteed in finally.
    """
    try:
        import pythoncom
        import win32com.client
        import win32process
    except ImportError:
        return Result("Excel (COM)", False, "skipped -- pywin32 not available", fatal=True)

    excel = None
    pid = None
    notes: list[str] = []
    result: Result
    pythoncom.CoInitialize()
    try:
        # DispatchEx so we never attach to an Excel the user already has open.
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        # msoAutomationSecurityForceDisable -- macros never run (constraint 2).
        excel.AutomationSecurity = 3
        version = excel.Version
        build = getattr(excel, "Build", "?")
        try:
            _, pid = win32process.GetWindowThreadProcessId(excel.Hwnd)
        except Exception:
            notes.append("could not resolve Excel PID from window handle")
        detail = f"version {version} (build {build})"
        if pid:
            detail += f", probe PID {pid}"
        result = Result("Excel (COM)", True, detail, notes=notes)
    except Exception as exc:
        result = Result("Excel (COM)", False, f"could not start Excel via COM: {exc}", fatal=True)
    finally:
        try:
            if excel is not None:
                excel.Quit()
        except Exception as exc:  # cleanup is best effort, but must be reported
            notes.append(f"Quit() raised: {exc}")
        excel = None
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
        if pid and not _wait_for_pid_exit(pid):
            notes.append(
                f"WARNING: EXCEL.EXE PID {pid} still running "
                f"{PID_EXIT_TIMEOUT:.0f}s after Quit() -- orphaned process"
            )
    return result


def _wait_for_pid_exit(pid: int, timeout: float = PID_EXIT_TIMEOUT) -> bool:
    """Poll until the PID is gone. Returns True if it exited within timeout.

    Excel Quit() returns before the process has actually torn down, so an
    immediate tasklist check reports a false orphan. Anything still alive
    after the timeout is a genuine leak.
    """
    deadline = time.monotonic() + timeout
    while True:
        if not _pid_alive(pid):
            return True
        if time.monotonic() >= deadline:
            return False
        time.sleep(0.25)


def _pid_alive(pid: int) -> bool:
    try:
        out = subprocess.run(
            ["tasklist", "/FI", f"PID eq {pid}", "/NH"],
            capture_output=True,
            text=True,
            timeout=15,
        ).stdout
    except Exception:
        return False
    return "EXCEL.EXE" in out.upper()


def check_trust_center() -> Result:
    """Constraint 1: AccessVBOM must be 1 or VBProject access is blocked."""
    try:
        import winreg
    except ImportError:
        return Result("Trust Center AccessVBOM", False, "winreg unavailable", fatal=True)

    found: list[tuple[str, int]] = []
    unreadable: list[str] = []
    # Office 16.0 covers 2016/2019/2021/365; older versions listed for completeness.
    for ver in ("16.0", "15.0", "14.0"):
        key_path = rf"Software\Microsoft\Office\{ver}\Excel\Security"
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path) as key:
                value, _ = winreg.QueryValueEx(key, "AccessVBOM")
                found.append((ver, int(value)))
        except FileNotFoundError:
            continue
        except OSError as exc:
            unreadable.append(f"{ver}: {exc}")

    if not found:
        detail = (
            "AccessVBOM not set under "
            "HKCU\\Software\\Microsoft\\Office\\<ver>\\Excel\\Security -- treated as disabled"
        )
        return Result("Trust Center AccessVBOM", False, detail, fatal=True, notes=unreadable)

    ok = any(val == 1 for _, val in found)
    detail = "HKCU ... Excel\\Security\\AccessVBOM: " + ", ".join(
        f"{ver}={val}" for ver, val in found
    )
    if not ok:
        detail += " -- VBA project access is BLOCKED"
    return Result("Trust Center AccessVBOM", ok, detail, fatal=not ok, notes=unreadable)


def check_git() -> Result:
    exe = shutil.which("git")
    if not exe:
        return Result("Git", False, "git not found on PATH", fatal=True)
    try:
        out = subprocess.run(
            [exe, "--version"], capture_output=True, text=True, timeout=20
        ).stdout.strip()
    except Exception as exc:
        return Result("Git", False, f"git found at {exe} but failed to run: {exc}", fatal=True)
    return Result("Git", True, f"{out} ({exe})")


def check_onedrive_path() -> Result:
    """Constraint 8: OneDrive-synced paths cause save/lock havoc."""
    root = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    if "onedrive" in root.lower():
        return Result(
            "Project path (OneDrive)",
            False,
            f"project is under a OneDrive-synced path: {root}",
            fatal=False,
            notes=["Move the project (and workbooks) to a local, non-synced folder."],
        )
    return Result("Project path (OneDrive)", True, f"not OneDrive-synced: {root}")


CHECKS = (
    check_windows,
    check_python,
    check_pywin32,
    check_excel,
    check_trust_center,
    check_git,
    check_onedrive_path,
)


def main() -> int:
    print("Excel VBA AI Agent -- environment check")
    print("=" * 72)

    results: list[Result] = []
    for check in CHECKS:
        try:
            result = check()
        except Exception as exc:  # a check blowing up is a FAIL, not a crash
            result = Result(check.__name__, False, f"check raised: {exc!r}", fatal=True)
        results.append(result)
        status = "PASS" if result.passed else "FAIL"
        print(f"[{status}] {result.name:<26} {result.detail}")
        for note in result.notes:
            print(f"         - {note}")

    print("=" * 72)
    failed = [r for r in results if not r.passed]
    if not failed:
        print("All checks PASSED.")
        return 0

    print(f"{len(failed)} check(s) FAILED: " + ", ".join(r.name for r in failed))

    trust = next((r for r in results if r.name.startswith("Trust Center") and not r.passed), None)
    if trust:
        print("\nTrust access to the VBA project object model is NOT enabled.")
        print("STOP: VBA discovery and export cannot work until this is on.")
        print(TRUST_CENTER_INSTRUCTIONS)

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
