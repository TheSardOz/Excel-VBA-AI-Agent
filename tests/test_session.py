"""Smoke test for tools/excel_session.py (Phase 2 verification).

Runnable as a plain script -- no pytest needed:

    .venv\\Scripts\\python.exe tests\\test_session.py

Proves:
  1. a session starts, reports the Excel version, and exits clean
  2. the tracked PID is gone afterwards (no orphaned EXCEL.EXE)
  3. cleanup still happens when the session body raises
  4. extension validation accepts .xlsm/.xlsb/.xls and rejects the rest
  5. a missing workbook is reported, not crashed on

Exit code 0 if every check passes, 1 otherwise.
"""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.excel_session import (  # noqa: E402
    SUPPORTED_EXTENSIONS,
    ExcelSession,
    UnsupportedWorkbookError,
    WorkbookNotFoundError,
    _pid_alive,
    _wait_for_pid_exit,
    is_supported_workbook,
)

_failures: list[str] = []


def check(label: str, condition: bool, detail: str = "") -> None:
    status = "PASS" if condition else "FAIL"
    print(f"  [{status}] {label}" + (f" -- {detail}" if detail else ""))
    if not condition:
        _failures.append(label)


def test_happy_path() -> None:
    """A session opens, reports its version, and leaves nothing behind."""
    print("1. session lifecycle")
    with ExcelSession() as session:
        version = session.version
        pid = session.pid
        check("Excel version readable", bool(version), f"version {version}")
        check("PID tracked", pid is not None, f"PID {pid}")
        check("process alive during session", _pid_alive(pid) if pid else False)

    check("no leak warnings", not session.warnings, "; ".join(session.warnings) or "none")
    check(
        "PID gone after exit",
        _wait_for_pid_exit(pid) if pid else True,
        f"PID {pid} terminated",
    )


def test_exception_mid_session() -> None:
    """Constraint 3: cleanup is proven under failure, not just success."""
    print("2. exception raised mid-session")

    class Boom(RuntimeError):
        pass

    pid = None
    session = None
    raised = False
    try:
        with ExcelSession() as session:
            pid = session.pid
            raise Boom("deliberate failure inside the session body")
    except Boom:
        raised = True

    check("exception propagates (not swallowed)", raised)
    check(
        "PID gone after exception",
        _wait_for_pid_exit(pid) if pid else False,
        f"PID {pid} terminated despite the raise",
    )
    check(
        "no leak warnings after exception",
        bool(session) and not session.warnings,
        "; ".join(session.warnings) if session and session.warnings else "none",
    )


def test_extension_validation() -> None:
    """Accept .xlsm/.xlsb/.xls; reject everything else."""
    print("3. workbook extension validation")
    check(
        "supported list is xlsm/xlsb/xls",
        SUPPORTED_EXTENSIONS == (".xlsm", ".xlsb", ".xls"),
        str(SUPPORTED_EXTENSIONS),
    )
    for ext in (".xlsm", ".xlsb", ".xls", ".XLSM", ".XlsB"):
        check(f"accepts {ext}", is_supported_workbook(f"workbooks/Book{ext}"))
    for ext in (".xlsx", ".csv", ".txt", ".docx", ""):
        check(f"rejects {ext or '(none)'}", not is_supported_workbook(f"workbooks/Book{ext}"))

    with ExcelSession() as session:
        try:
            session.open_workbook("workbooks/NotAWorkbook.xlsx")
            check("open_workbook raises on .xlsx", False)
        except UnsupportedWorkbookError as exc:
            check("open_workbook raises on .xlsx", True, str(exc))

        try:
            session.open_workbook("workbooks/DoesNotExist.xlsm")
            check("open_workbook raises on missing file", False)
        except WorkbookNotFoundError as exc:
            check("open_workbook raises on missing file", True, str(exc))


def test_real_workbook() -> None:
    """Open a real workbook if the user has dropped one in workbooks/."""
    print("4. real workbook open (optional)")
    candidates = [
        p
        for p in Path("workbooks").glob("*")
        if p.is_file() and is_supported_workbook(p) and not p.name.startswith("~$")
    ]
    if not candidates:
        print("  [SKIP] no workbook in workbooks/ -- drop an .xlsm/.xlsb/.xls to exercise this")
        return

    target = candidates[0]
    with ExcelSession() as session:
        wb = session.open_workbook(target)
        check("workbook opened", wb.Name == target.name, wb.Name)
        check("opened read-only", bool(wb.ReadOnly))
        check("sheets visible", wb.Worksheets.Count > 0, f"{wb.Worksheets.Count} sheets")
        pid = session.pid
    check("PID gone after real open", _wait_for_pid_exit(pid) if pid else False)


def main() -> int:
    print("ExcelSession smoke test")
    print("=" * 72)
    for test in (
        test_happy_path,
        test_exception_mid_session,
        test_extension_validation,
        test_real_workbook,
    ):
        try:
            test()
        except Exception as exc:
            check(f"{test.__name__} raised", False, repr(exc))
        print()

    print("=" * 72)
    if _failures:
        print(f"{len(_failures)} FAILED: " + ", ".join(_failures))
        return 1
    print("All checks PASSED.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
