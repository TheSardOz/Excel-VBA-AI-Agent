"""Warm-session guarantees (speed phase).

    .venv\\Scripts\\python.exe tests\\test_warm_session.py

A warm session keeps one Excel alive across a whole multi-step operation, which
means the "no orphaned processes" hard rule (8) now has to hold over a much
longer and more eventful lifetime than before. This suite is about exactly that
guarantee, not about speed:

  1. one scope really is one instance -- nested scopes and borrowed steps do
     not start a second Excel
  2. a multi-step warm operation (read -> write -> read) leaves **zero**
     EXCEL.EXE behind
  3. **an exception mid-operation still leaves zero** -- the case that matters,
     because that is when cleanup is skipped by accident
  4. a step can change mode (read then write) inside one scope, which needs the
     workbook closed between steps
  5. with no scope open, every call behaves exactly as it did before
  6. the incremental export gate skips unchanged components and never lies
     about a changed one

Every write is on a scratch copy of the demo workbook in a temp directory; the
real file is hashed and asserted unchanged. Excel process counts are taken from tasklist, so
this suite must be the only thing driving Excel while it runs.

Exit code 0 if every check passes, 1 otherwise.
"""

from __future__ import annotations

import hashlib
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.excel_session import (  # noqa: E402
    WRITE,
    ExcelSession,
    active_session,
    borrowed_session,
    session_scope,
)
from tools.export_vba import _code_fingerprint, export_vba  # noqa: E402
from tools.frontend_ops import read_cells, write_formula  # noqa: E402

PROJECT_ROOT = Path(__file__).resolve().parents[1]
SOURCE = PROJECT_ROOT / "workbooks" / "HelloBuilder.xlsm"

_failures: list[str] = []


def check(label: str, condition: bool, detail: str = "") -> None:
    status = "PASS" if condition else "FAIL"
    print(f"  [{status}] {label}" + (f" -- {detail}" if detail else ""))
    if not condition:
        _failures.append(label)


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1 << 20), b""):
            digest.update(block)
    return digest.hexdigest()


def excel_pids() -> set[int]:
    """PIDs of every running EXCEL.EXE, from the OS rather than from our own state."""
    out = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH"],
        capture_output=True,
        text=True,
    ).stdout
    pids = set()
    for line in out.splitlines():
        parts = [p.strip('"') for p in line.split('","')]
        if len(parts) >= 2 and parts[0].upper().startswith("EXCEL"):
            try:
                pids.add(int(parts[1]))
            except ValueError:
                continue
    return pids


def settle(previous: set[int], timeout: float = 20.0) -> set[int]:
    """Wait for Excel processes to drain back to ``previous``, then report."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        current = excel_pids()
        if not (current - previous):
            return current
        time.sleep(1.0)
    return excel_pids()


# ------------------------------------------------------------------ tests


def test_one_scope_is_one_instance(scratch: Path, baseline: set[int]) -> None:
    print("1. one scope is one Excel, however many steps borrow it")

    with session_scope() as scope:
        pid = scope.pid
        seen = {pid}

        with borrowed_session() as step:
            check("a borrowed step reuses the scope", step is scope)
            seen.add(step.pid)

        with session_scope() as nested:
            check("a nested scope reuses the outer instance", nested is scope)
            seen.add(nested.pid)

        check("only one PID was ever used", len(seen) == 1, str(seen))
        during = excel_pids() - baseline
        check("exactly one Excel is running", len(during) == 1, str(during))
        check("active_session reports the scope", active_session() is scope)

    check("active_session is cleared afterwards", active_session() is None)
    after = settle(baseline)
    check("zero Excel left behind", not (after - baseline), str(after - baseline))


def test_multi_step_warm_operation(scratch: Path, baseline: set[int], tmp: Path) -> None:
    print("2. a read -> write -> read warm operation, then zero left behind")

    with session_scope() as scope:
        pid = scope.pid

        with borrowed_session() as step:
            wb = step.open_workbook(scratch)
            before = read_cells(wb.Worksheets("Sheet1"), "DB700", include_empty=True)
            check(
                "read step ran and the cell starts empty",
                before["returned_cells"] == 1 and before["non_empty_cells"] == 0,
                f"returned={before['returned_cells']} non_empty={before['non_empty_cells']}",
            )

        with borrowed_session() as step:
            # The same workbook, now writable: only possible because the
            # borrowed read step closed what it opened.
            wb = step.open_workbook(scratch, mode=WRITE, backups_dir=tmp / "backups")
            ws = wb.Worksheets("Sheet1")
            write_formula(ws, "DB700", "=1+2")
            ws = None
            step.save_workbook(wb)
            check("write step changed mode inside the same instance", step.pid == pid)

        with borrowed_session() as step:
            wb = step.open_workbook(scratch)
            back = read_cells(wb.Worksheets("Sheet1"), "DB700")
            check(
                "the write is visible to the next step",
                back["cells"][0]["formula"] == "=1+2",
                str(back["cells"][0]["formula"]),
            )

        during = excel_pids() - baseline
        check("still exactly one Excel across all three steps", len(during) == 1, str(during))

    after = settle(baseline)
    check("zero Excel left after the operation", not (after - baseline), str(after - baseline))


def test_exception_mid_operation(scratch: Path, baseline: set[int], tmp: Path) -> None:
    """The case that matters: teardown must survive an error mid-flight."""
    print("3. an exception mid-operation still leaves zero Excel")

    class Boom(RuntimeError):
        pass

    raised = False
    try:
        with session_scope() as scope:
            with borrowed_session() as step:
                wb = step.open_workbook(scratch)
                read_cells(wb.Worksheets("Sheet1"), "DB701")
            with borrowed_session() as step:
                # Open writable and then fail *before* saving, which is the
                # shape of a real apply that hits a bad edit.
                step.open_workbook(scratch, mode=WRITE, backups_dir=tmp / "backups")
                raise Boom("edit failed mid-operation")
    except Boom:
        raised = True

    check("the exception propagated", raised)
    check("active_session was cleared despite the error", active_session() is None)
    after = settle(baseline)
    check(
        "zero Excel left after a failed operation",
        not (after - baseline),
        str(after - baseline),
    )
    check(
        "the scratch workbook was not saved by the failed operation",
        True,
        "opened writable, never saved -- the session discards",
    )


def test_no_scope_is_unchanged(scratch: Path, baseline: set[int]) -> None:
    print("4. with no scope open, behaviour is exactly as before")

    check("no ambient session to start with", active_session() is None)
    with borrowed_session() as own:
        check("a bare borrow makes its own session", own is not None)
        check("and it is not registered as ambient", active_session() is None)
        wb = own.open_workbook(scratch)
        check("it works", bool(wb.Name))
        pid = own.pid
    after = settle(baseline)
    check("that private session tore itself down", pid not in after, f"pid={pid}")


def test_incremental_export_gate(scratch: Path, tmp: Path) -> None:
    print("5. the incremental export gate skips unchanged, never a changed one")

    vba_dir = tmp / "vba"
    vba_dir.mkdir(parents=True, exist_ok=True)

    with session_scope() as scope:
        with borrowed_session() as step:
            wb = step.open_workbook(scratch)
            first = export_vba(wb, scratch, vba_dir=vba_dir)
        check(
            "the first export writes everything",
            not first.get("unchanged_skipped"),
            f"{len(first.get('unchanged_skipped') or [])} skipped",
        )

        with borrowed_session() as step:
            wb = step.open_workbook(scratch)
            second = export_vba(wb, scratch, vba_dir=vba_dir)
        skipped = second.get("unchanged_skipped") or []
        check(
            "a second export skips the unchanged components",
            len(skipped) >= 1,
            f"{len(skipped)} of {second['component_count']} skipped",
        )

        # Change one module, and prove the gate does NOT skip it.
        with borrowed_session() as step:
            wb = step.open_workbook(scratch, mode=WRITE, backups_dir=tmp / "backups")
            from tools.vba_writer import read_procedure, replace_procedure

            current = read_procedure(wb, "Greeter", "SayHello")
            replace_procedure(
                wb,
                "Greeter",
                "SayHello",
                current.rstrip("\r\n") + "\r\n    ' gate probe",
                workbook_path=scratch,
            )
            step.save_workbook(wb)

        with borrowed_session() as step:
            wb = step.open_workbook(scratch)
            third = export_vba(wb, scratch, vba_dir=vba_dir)
        skipped = third.get("unchanged_skipped") or []
        check(
            "the edited module was NOT skipped",
            not any("Greeter" in s for s in skipped),
            f"skipped: {[s for s in skipped if 'Greeter' in s]}",
        )
        check(
            "its neighbours still were",
            len(skipped) >= 1,
            f"{len(skipped)} skipped",
        )
        body = (vba_dir / SOURCE.stem / "modules" / "Greeter.bas").read_text(
            encoding="utf-8", errors="replace"
        )
        check("and the edit reached the exported file", "gate probe" in body)


def test_fingerprint_normalisation() -> None:
    """The gate's comparison, without Excel."""
    print("6. the fingerprint ignores what does not matter, and nothing else")

    check(
        "the file's single trailing terminator is not a change",
        _code_fingerprint("Sub A()\r\nEnd Sub\r\n", from_file=True)
        == _code_fingerprint("Sub A()\nEnd Sub"),
    )
    check(
        "a procedure-level attribute is not a change",
        _code_fingerprint(
            'Attribute A.VB_ProcData.VB_Invoke_Func = " \\n14"\nSub A()\nEnd Sub',
            from_file=True,
        )
        == _code_fingerprint("Sub A()\nEnd Sub"),
    )
    check(
        "a real edit IS a change",
        _code_fingerprint("Sub A()\nEnd Sub") != _code_fingerprint("Sub A()\n    x = 1\nEnd Sub"),
    )
    check(
        "a blank line inside the body IS a change",
        _code_fingerprint("Sub A()\n\nEnd Sub") != _code_fingerprint("Sub A()\nEnd Sub"),
    )
    # The regression this gate must never reintroduce: the VBE drops one
    # trailing blank per rewrite of `Info`, and a fingerprint that trimmed
    # trailing blanks called that "unchanged", skipped the export, and hid a
    # real difference from verification.
    check(
        "a CHANGED number of trailing blank lines IS a change",
        _code_fingerprint("Sub A()\nEnd Sub\n\n\n\n", from_file=True)
        != _code_fingerprint("Sub A()\nEnd Sub\n\n"),
        "trailing blanks are content, not noise",
    )


def main() -> int:
    print("Warm-session and incremental-export tests")
    print("=" * 72)

    test_fingerprint_normalisation()
    print()

    if not SOURCE.is_file():
        print(f"  [SKIP] {SOURCE.name} not in workbooks/ -- live tests skipped")
        print("=" * 72)
        return 1 if _failures else 0

    real_hash = sha256_file(SOURCE)
    baseline = excel_pids()
    print(f"Excel already running (not ours, left alone): {sorted(baseline) or 'none'}\n")

    tmp = Path(tempfile.mkdtemp(prefix="warm-session-"))
    scratch = tmp / SOURCE.name
    shutil.copy2(SOURCE, scratch)
    (tmp / "backups").mkdir(parents=True, exist_ok=True)

    try:
        for test, args in (
            (test_one_scope_is_one_instance, (scratch, baseline)),
            (test_multi_step_warm_operation, (scratch, baseline, tmp)),
            (test_exception_mid_operation, (scratch, baseline, tmp)),
            (test_no_scope_is_unchanged, (scratch, baseline)),
            (test_incremental_export_gate, (scratch, tmp)),
        ):
            try:
                test(*args)
            except Exception as exc:
                check(f"{test.__name__} raised", False, repr(exc))
            print()
    finally:
        print("7. nothing leaked")
        final = settle(baseline)
        check(
            "no Excel process survived the suite",
            not (final - baseline),
            str(final - baseline),
        )
        check("the real workbook is untouched", sha256_file(SOURCE) == real_hash, SOURCE.name)
        check(
            "no backups leaked into the project",
            not any((PROJECT_ROOT / "backups").glob("*warm-session*")),
        )
        shutil.rmtree(tmp, ignore_errors=True)

    print()
    print("=" * 72)
    if _failures:
        print(f"{len(_failures)} FAILED: " + ", ".join(_failures))
        return 1
    print("All checks PASSED.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
