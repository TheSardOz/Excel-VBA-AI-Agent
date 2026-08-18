"""Round-trip tests for tools/vba_writer.py (editing guide, Phase 2 Step 2.2).

    .venv\\Scripts\\python.exe tests\\test_vba_writer.py

**Everything runs on a scratch copy in a temp directory.** The workbook in
`workbooks/` is never opened writable, and its SHA-256 is asserted unchanged at
the end.

The round trip under test is the real one:

    write via CodeModule -> save -> re-export -> compare exported text

A "zero diff" here means the exported file is byte-identical to the export taken
before the write, which is the property the whole pipeline depends on.

Covered:

  1. code preparation -- attribute stripping and the rule 9 refusal
  2. procedure listing and reading
  3. replace a procedure with itself       -> zero diff
  4. replace with a one-line change        -> exactly that line differs
  5. worksheet module (rule 8 in-place)    -> zero diff
  6. ThisWorkbook   (rule 8 in-place)      -> zero diff
  7. add + delete a scratch module         -> tree returns to clean
  8. non-UTF-8 module (Info, cp1252)       -> round-trips unchanged
  9. refusals: UserForms, document deletion, procedure attributes
 10. the real workbook was never touched

Exit code 0 if every check passes, 1 otherwise.
"""

from __future__ import annotations

import hashlib
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.excel_session import WRITE, ExcelSession, is_supported_workbook  # noqa: E402
from tools.export_vba import export_root_for, export_vba  # noqa: E402
from tools.vba_writer import (  # noqa: E402
    AttributeLineError,
    ComponentNotFoundError,
    UnsupportedComponentError,
    add_module,
    delete_module,
    has_procedure_attributes,
    list_procedures,
    prepare_code,
    read_exported_source,
    read_procedure,
    replace_module_code,
    replace_procedure,
)

# A UserForm in the fixture workbook, if it has one -- UserForms are refused
# by every write primitive and this checks that refusal.
USERFORM_NAME = "UserForm1"

# The built-from-nothing demo workbook. Suites that need a richer fixture
# skip it rather than assert against a workbook that lacks their objects.
DEMO_WORKBOOK = "HelloBuilder.xlsm"

_failures: list[str] = []


def check(label: str, condition: bool, detail: str = "") -> None:
    status = "PASS" if condition else "FAIL"
    print(f"  [{status}] {label}" + (f" -- {detail}" if detail else ""))
    if not condition:
        _failures.append(label)


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    return sha256_bytes(path.read_bytes())


def _find_workbook() -> Path | None:
    folder = Path(__file__).resolve().parents[1] / "workbooks"
    for p in sorted(folder.glob("*")):
        if p.name == DEMO_WORKBOOK:
            continue  # minimal by design; these suites need a richer fixture
        if p.is_file() and is_supported_workbook(p) and not p.name.startswith("~$"):
            return p
    return None


# --------------------------------------------------------------- pure tests


def test_prepare_code() -> None:
    print("1. code preparation (rule 9)")

    with_header = (
        'VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  \'True\r\nEND\r\n'
        'Attribute VB_Name = "Foo"\r\nAttribute VB_Exposed = True\r\n'
        "Sub Hello()\r\nEnd Sub\r\n"
    )
    out = prepare_code(with_header)
    check("VERSION line stripped", "VERSION" not in out)
    check("BEGIN/END block stripped", "MultiUse" not in out)
    check("file-level Attributes stripped", "Attribute VB_" not in out)
    check("code preserved", out == "Sub Hello()\r\nEnd Sub", repr(out))
    check("CRLF normalised", "\r\n" in out and "\n\n" not in out)

    plain = prepare_code("Sub A()\nEnd Sub")
    check("bare LF input normalised to CRLF", plain == "Sub A()\r\nEnd Sub", repr(plain))

    proc_attr = 'Sub Column_chart()\r\nAttribute Column_chart.VB_ProcData.VB_Invoke_Func = " \\n14"\r\nEnd Sub'
    check("procedure attributes detected", has_procedure_attributes(proc_attr) == ["Column_chart"])
    try:
        prepare_code(proc_attr)
        check("procedure attributes refused", False)
    except AttributeLineError as exc:
        check("procedure attributes refused", True, str(exc)[:60])

    check("empty input is fine", prepare_code("") == "")


# --------------------------------------------------------------- live tests


class Harness:
    """A scratch workbook with an export baseline, for round-trip comparison."""

    def __init__(self, scratch: Path, vba_dir: Path):
        self.scratch = scratch
        self.vba_dir = vba_dir
        self.baseline: dict[str, bytes] = {}

    def export(self) -> dict[str, bytes]:
        """Export the scratch workbook and return {relative path: bytes}."""
        with ExcelSession() as session:
            wb = session.open_workbook(self.scratch)
            export_vba(wb, self.scratch, vba_dir=self.vba_dir)
        root = export_root_for(self.scratch, self.vba_dir)
        return {
            str(p.relative_to(root)).replace("\\", "/"): p.read_bytes()
            for p in sorted(root.rglob("*"))
            if p.is_file()
        }

    def snapshot(self) -> None:
        self.baseline = self.export()

    def diff(self) -> dict[str, str]:
        """{path: what changed} against the baseline."""
        current = self.export()
        changes: dict[str, str] = {}
        for path in sorted(set(self.baseline) | set(current)):
            old, new = self.baseline.get(path), current.get(path)
            if old == new:
                continue
            if old is None:
                changes[path] = "added"
            elif new is None:
                changes[path] = "removed"
            else:
                changes[path] = "modified"
        return changes

    def text_of(self, relative: str) -> str:
        root = export_root_for(self.scratch, self.vba_dir)
        text, _ = read_exported_source(root / relative)
        return text


def _write(harness: Harness, operation) -> dict:
    """Open writable, run one operation, save, close. Returns its result."""
    with ExcelSession() as session:
        wb = session.open_workbook(harness.scratch, mode=WRITE)
        result = operation(wb)
        session.save_workbook(wb)
    return result


def test_listing(harness: Harness) -> None:
    print("2. procedure listing and reading")
    with ExcelSession() as session:
        wb = session.open_workbook(harness.scratch)
        procs = list_procedures(wb, "Utilities")
        names = [p["name"] for p in procs]
        check("procedures found", len(procs) == 5, f"{len(procs)}: {names}")
        check("expected names", "RefrershFunction" in names and "Clean_Cache" in names)
        check(
            "spans look sane",
            all(p["start_line"] >= 1 and p["line_count"] > 0 for p in procs),
        )
        check(
            "body_line inside span",
            all(p["start_line"] <= p["body_line"] <= p["end_line"] for p in procs),
        )
        source = read_procedure(wb, "Utilities", "OptimizedMode")
        check("read_procedure returns source", "OptimizedMode" in source, f"{len(source)} chars")


def test_replace_with_itself(harness: Harness) -> None:
    """The core property: writing a procedure back unchanged changes nothing."""
    print("3. replace a procedure with itself -> zero diff")
    with ExcelSession() as session:
        wb = session.open_workbook(harness.scratch)
        original = read_procedure(wb, "Utilities", "OptimizedMode")

    result = _write(
        harness, lambda wb: replace_procedure(wb, "Utilities", "OptimizedMode", original)
    )
    check("line count unchanged", result["lines_before"] == result["lines_after"],
          f"{result['lines_before']} -> {result['lines_after']}")

    changes = harness.diff()
    check("export is byte-identical", changes == {}, str(changes))


def test_replace_one_line(harness: Harness) -> None:
    print("4. one-line change -> exactly that line differs")
    with ExcelSession() as session:
        wb = session.open_workbook(harness.scratch)
        original = read_procedure(wb, "Utilities", "OptimizedMode")

    marker = "    ' round-trip marker"
    lines = original.replace("\r\n", "\n").split("\n")
    insert_at = next(i for i, ln in enumerate(lines) if ln.strip().startswith("Public Sub")) + 1
    modified = "\n".join(lines[:insert_at] + [marker] + lines[insert_at:])

    before_text = harness.text_of("modules/Utilities.bas")
    result = _write(
        harness, lambda wb: replace_procedure(wb, "Utilities", "OptimizedMode", modified)
    )
    check("one line added", result["lines_after"] == result["lines_before"] + 1,
          f"{result['lines_before']} -> {result['lines_after']}")

    changes = harness.diff()
    check("exactly one file changed", list(changes) == ["modules/Utilities.bas"], str(changes))

    after_text = harness.text_of("modules/Utilities.bas")
    before_lines = before_text.replace("\r\n", "\n").split("\n")
    after_lines = after_text.replace("\r\n", "\n").split("\n")
    added = [ln for ln in after_lines if ln not in before_lines]
    removed = [ln for ln in before_lines if ln not in after_lines]
    check("exactly one line added", added == [marker], str(added))
    check("nothing removed", removed == [], str(removed))

    # Put it back and confirm the tree returns to baseline.
    _write(harness, lambda wb: replace_procedure(wb, "Utilities", "OptimizedMode", original))
    check("revert restores baseline", harness.diff() == {}, str(harness.diff()))


def test_worksheet_module(harness: Harness) -> None:
    """Rule 8: document modules are edited in place."""
    print("5. worksheet module edited in place (rule 8)")
    component = "Weekly_View"
    before = harness.text_of(f"worksheets/{component}.cls")
    body = prepare_code(before)

    result = _write(harness, lambda wb: replace_module_code(wb, component, body))
    check("reported as document", result["component_type"] == "document", str(result["component_type"]))
    check("in_place flag set", result["in_place"] is True)
    check("line count preserved", result["lines_before"] == result["lines_after"],
          f"{result['lines_before']} -> {result['lines_after']}")
    check("export byte-identical", harness.diff() == {}, str(harness.diff()))


def test_thisworkbook(harness: Harness) -> None:
    print("6. ThisWorkbook edited in place (rule 8)")
    before = harness.text_of("workbook/ThisWorkbook.cls")
    body = prepare_code(before)

    result = _write(harness, lambda wb: replace_module_code(wb, "ThisWorkbook", body))
    check("in_place flag set", result["in_place"] is True)
    check("line count preserved", result["lines_before"] == result["lines_after"],
          f"{result['lines_before']} -> {result['lines_after']}")
    check("export byte-identical", harness.diff() == {}, str(harness.diff()))


def test_add_delete_module(harness: Harness) -> None:
    print("7. add then delete a scratch module -> tree returns to clean")
    name = "ZZ_ScratchModule"
    code = "Option Explicit\r\n\r\nSub ScratchPing()\r\n    Debug.Print \"ping\"\r\nEnd Sub"

    result = _write(harness, lambda wb: add_module(wb, name, "standard", code))
    check("module created", result["operation"] == "add_module")
    check("code landed", result["lines_after"] > 0, f"{result['lines_after']} lines")

    changes = harness.diff()
    check("exactly one file added", changes == {f"modules/{name}.bas": "added"}, str(changes))

    result = _write(harness, lambda wb: delete_module(wb, name))
    check("module deleted", result["operation"] == "delete_module")
    check("tree back to baseline", harness.diff() == {}, str(harness.diff()))


def test_non_utf8_module(harness: Harness) -> None:
    """Rule 10: the cp1252 module must survive a round trip byte-for-byte."""
    print("8. non-UTF-8 module (Info, cp1252) round-trips unchanged")
    root = export_root_for(harness.scratch, harness.vba_dir)
    info_path = root / "modules/Info.bas"
    text, encoding = read_exported_source(info_path)
    check("Info.bas is not UTF-8", encoding == "cp1252", f"detected {encoding}")
    non_ascii = [c for c in text if ord(c) > 127]
    check("contains non-ASCII", bool(non_ascii), f"{len(non_ascii)} char(s): {non_ascii[:3]!r}")

    body = prepare_code(text)
    result = _write(harness, lambda wb: replace_module_code(wb, "Info", body))
    check("line count preserved", result["lines_before"] == result["lines_after"],
          f"{result['lines_before']} -> {result['lines_after']}")
    check("export byte-identical", harness.diff() == {}, str(harness.diff()))

    _, encoding_after = read_exported_source(info_path)
    check("encoding preserved", encoding_after == "cp1252", f"now {encoding_after}")


def test_refusals(harness: Harness) -> None:
    print("9. refusals")
    with ExcelSession() as session:
        wb = session.open_workbook(harness.scratch)

        for name, action in ((USERFORM_NAME, "UserForm"),):
            try:
                list_procedures(wb, name)
                check(f"{action} refused", False)
            except UnsupportedComponentError as exc:
                check(f"{action} refused", True, str(exc)[:55])

        try:
            delete_module(wb, "Weekly_View")
            check("document module deletion refused", False)
        except UnsupportedComponentError as exc:
            check("document module deletion refused", True, str(exc)[:55])

        try:
            replace_procedure(wb, "Nope_NotAModule", "X", "Sub X()\nEnd Sub")
            check("missing component refused", False)
        except ComponentNotFoundError as exc:
            check("missing component refused", True, str(exc)[:45])

        # Rule 9 against the real case in this workbook.
        try:
            replace_procedure(
                wb, "Dashboard_macro", "Column_chart",
                "Sub Column_chart()\nEnd Sub",
                workbook_path=harness.scratch,
            )
            check("procedure-attribute case refused", False)
        except AttributeLineError as exc:
            check("procedure-attribute case refused", True, str(exc)[:55])

    check("no writes happened during refusals", harness.diff() == {}, str(harness.diff()))



# These live tests need a workbook containing specific VBA components (several
# attribute-free procedures, a UserForm, a worksheet module). The demo workbook
# is deliberately minimal, so rather than assert against whatever happens to be
# in workbooks/ -- which is how a suite silently changes subject -- they skip.
FIXTURE_NOTE = (
    "needs a fixture workbook with several VBA components; the demo workbook "
    "is minimal by design"
)

def main() -> int:
    print("VBA writer round-trip tests")
    print("=" * 72)

    try:
        test_prepare_code()
    except Exception as exc:
        check("test_prepare_code raised", False, repr(exc))
    print()

    source = _find_workbook()
    if source is None:
        print("  [SKIP] no workbook in workbooks/ -- live tests skipped")
        print("=" * 72)
        return 1 if _failures else 0

    real_hash = sha256_file(source)

    with tempfile.TemporaryDirectory(prefix="vbawrite-") as tmpdir:
        tmp = Path(tmpdir)
        scratch = tmp / source.name
        shutil.copy2(source, scratch)
        print(f"scratch copy: {scratch}\n")

        harness = Harness(scratch, tmp / "vba")
        harness.snapshot()
        print(f"baseline export: {len(harness.baseline)} files\n")

        for test in (
            test_listing,
            test_replace_with_itself,
            test_replace_one_line,
            test_worksheet_module,
            test_thisworkbook,
            test_add_delete_module,
            test_non_utf8_module,
            test_refusals,
        ):
            try:
                test(harness)
            except Exception as exc:
                check(f"{test.__name__} raised", False, repr(exc))
            print()

    print("10. the real workbook was never touched")
    check("workbooks/ file unchanged", sha256_file(source) == real_hash, source.name)
    print()

    print("=" * 72)
    if _failures:
        print(f"{len(_failures)} FAILED: " + ", ".join(_failures))
        return 1
    print("All checks PASSED.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
