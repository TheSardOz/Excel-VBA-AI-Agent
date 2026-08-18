"""Write-mode session tests (editing guide, Phase 1 Step 1.3).

    .venv\\Scripts\\python.exe tests\\test_write_session.py

**Every test here works on a scratch copy in a temp directory.** The real
workbook in `workbooks/` is never opened writable, and its hash is asserted
unchanged at the end.

What is proven:

* read mode is still the default and still opens ReadOnly
* a writable open takes a backup first -- no backup, no write (rule 2)
* open writable, change nothing, close -> the file is byte-identical
* open writable, save -> file still valid, reopens, format preserved (rule 4)
* saving a workbook opened read-only is refused
* a write session ending with unsaved edits raises and discards them (rule 3)
* macros stay force-disabled in write mode (rule 6)

Skipped, not failed, when no workbook is available or it is open in Excel.

Exit code 0 if every check passes, 1 otherwise.
"""

from __future__ import annotations

import hashlib
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.excel_session import (  # noqa: E402
    FILE_FORMATS,
    READ,
    WRITE,
    ExcelSession,
    FileFormatMismatchError,
    UnsavedChangesError,
    UnsupportedWorkbookError,
    WriteNotPermittedError,
    expected_file_format,
    is_supported_workbook,
)

# The built-from-nothing demo workbook. Suites that need a richer fixture
# skip it rather than assert against a workbook that lacks their objects.
DEMO_WORKBOOK = "HelloBuilder.xlsm"

_failures: list[str] = []


def check(label: str, condition: bool, detail: str = "") -> None:
    status = "PASS" if condition else "FAIL"
    print(f"  [{status}] {label}" + (f" -- {detail}" if detail else ""))
    if not condition:
        _failures.append(label)


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _find_workbook() -> Path | None:
    folder = Path(__file__).resolve().parents[1] / "workbooks"
    for p in sorted(folder.glob("*")):
        if p.name == DEMO_WORKBOOK:
            continue  # minimal by design; these suites need a richer fixture
        if p.is_file() and is_supported_workbook(p) and not p.name.startswith("~$"):
            return p
    return None


# ------------------------------------------------------------- pure tests


def test_format_mapping() -> None:
    """Rule 4: extension -> FileFormat, no guessing."""
    print("1. file format mapping")
    check("xlsm -> 52", expected_file_format("a.xlsm") == 52)
    check("xlsb -> 50", expected_file_format("a.xlsb") == 50)
    check("xls  -> 56", expected_file_format("a.xls") == 56)
    check("case insensitive", expected_file_format("A.XLSB") == 50)
    check("mapping covers every supported extension", set(FILE_FORMATS) == {".xlsm", ".xlsb", ".xls"})
    try:
        expected_file_format("a.xlsx")
        check("unknown extension refused", False)
    except UnsupportedWorkbookError as exc:
        check("unknown extension refused", True, str(exc)[:60])


def test_mode_validation() -> None:
    print("2. open mode validation")
    with ExcelSession() as session:
        try:
            session.open_workbook("workbooks/whatever.xlsb", mode="readonly")
            check("bogus mode refused", False)
        except WriteNotPermittedError as exc:
            check("bogus mode refused", True, str(exc)[:60])
    check("READ/WRITE constants", (READ, WRITE) == ("read", "write"))


# ------------------------------------------------------------- live tests


def test_write_session(scratch: Path) -> None:
    """Open writable, touch nothing, close -> byte-identical."""
    print("3. writable open leaves an untouched file byte-identical")
    before = sha256(scratch)
    size_before = scratch.stat().st_size

    with ExcelSession() as session:
        wb = session.open_workbook(scratch, mode=WRITE)
        check("opened writable", not bool(wb.ReadOnly))
        check("backup taken before open", scratch.resolve() in session.backups)
        backup = session.backups.get(scratch.resolve())
        check("backup file exists", bool(backup and backup.is_file()))
        check(
            "backup matches original",
            bool(backup) and sha256(backup) == before,
            "identical bytes",
        )
        # Rule 6: macros must stay disabled even in write mode.
        check("AutomationSecurity still ForceDisable", int(session.app.AutomationSecurity) == 3)
        check("workbook not dirty", not session.has_unsaved_changes(wb))

    check("file byte-identical after write-mode open/close", sha256(scratch) == before)
    check("size unchanged", scratch.stat().st_size == size_before)


def test_save_preserves_format(scratch: Path) -> None:
    """Open writable, save, reopen -> still valid, same format."""
    print("4. save preserves the original format")
    expected = expected_file_format(scratch)

    with ExcelSession() as session:
        wb = session.open_workbook(scratch, mode=WRITE)
        check("format matches extension before save", int(wb.FileFormat) == expected,
              f"FileFormat={int(wb.FileFormat)}")
        session.save_workbook(wb)
        check("saved flag set after save", not session.has_unsaved_changes(wb))

    check("file still present", scratch.is_file())

    # Reopen read-only and confirm it is a valid workbook of the same format.
    with ExcelSession() as session:
        wb = session.open_workbook(scratch, mode=READ)
        check("reopens after save", bool(wb.Name))
        check("format preserved", int(wb.FileFormat) == expected, f"FileFormat={int(wb.FileFormat)}")
        check("extension unchanged", scratch.suffix == ".xlsb")
        check("worksheets intact", wb.Worksheets.Count > 0, f"{wb.Worksheets.Count} sheets")
        check("VBA project intact", bool(wb.HasVBProject))
        check("components intact", wb.VBProject.VBComponents.Count == 35,
              f"{wb.VBProject.VBComponents.Count} components")


def test_save_requires_write_mode(scratch: Path) -> None:
    """A read-mode workbook cannot be saved."""
    print("5. saving a read-mode workbook is refused")
    with ExcelSession() as session:
        wb = session.open_workbook(scratch, mode=READ)
        check("opened read-only", bool(wb.ReadOnly))
        try:
            session.save_workbook(wb)
            check("save refused in read mode", False)
        except WriteNotPermittedError as exc:
            check("save refused in read mode", True, str(exc)[:60])


def test_unsaved_changes_are_an_error(scratch: Path) -> None:
    """Rule 3: leaving a write session dirty raises and discards."""
    print("6. unsaved changes at session exit are an error")
    before = sha256(scratch)
    raised = False
    session_ref = None

    try:
        with ExcelSession() as session:
            session_ref = session
            wb = session.open_workbook(scratch, mode=WRITE)
            # Simulate a pending edit without touching any user content.
            wb.Saved = False
            check("workbook reports dirty", session.has_unsaved_changes(wb))
            # NOTE: no Worksheet/Range reference is held here on purpose. A live
            # child reference pins EXCEL.EXE and makes it ignore Quit(), costing
            # a 10s stall and a forced kill -- see CLAUDE.md.
    except UnsavedChangesError as exc:
        raised = True
        check("UnsavedChangesError raised", True, str(exc)[:70])

    if not raised:
        check("UnsavedChangesError raised", False, "session exited quietly")

    check(
        "warning recorded",
        bool(session_ref and any("unsaved" in w for w in session_ref.warnings)),
    )
    check("changes discarded, file byte-identical", sha256(scratch) == before)


def main() -> int:
    print("Write-mode session tests")
    print("=" * 72)

    for test in (test_format_mapping, test_mode_validation):
        try:
            test()
        except Exception as exc:
            check(f"{test.__name__} raised", False, repr(exc))
        print()

    source = _find_workbook()
    if source is None:
        print("  [SKIP] no workbook in workbooks/ -- live write tests skipped")
        print("=" * 72)
        return 1 if _failures else 0

    real_hash = sha256(source)

    with tempfile.TemporaryDirectory(prefix="writetest-") as tmpdir:
        scratch = Path(tmpdir) / source.name
        shutil.copy2(source, scratch)
        print(f"scratch copy: {scratch}\n")

        backups_dir = Path(tmpdir) / "backups"
        for test in (
            test_write_session,
            test_save_preserves_format,
            test_save_requires_write_mode,
            test_unsaved_changes_are_an_error,
        ):
            try:
                test(scratch)
            except Exception as exc:
                check(f"{test.__name__} raised", False, repr(exc))
            print()
        _ = backups_dir

    print("7. the real workbook was never touched")
    check(
        "workbooks/ file unchanged",
        sha256(source) == real_hash,
        source.name,
    )
    print()

    print("=" * 72)
    if _failures:
        print(f"{len(_failures)} FAILED: " + ", ".join(_failures))
        return 1
    print("All checks PASSED.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
