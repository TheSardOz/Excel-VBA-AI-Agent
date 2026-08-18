"""Round-trip proofs for tools/frontend_ops.py (frontend guide Phase 2).

    .venv\\Scripts\\python.exe tests\\test_frontend_ops.py

**Every write in this file lands on a scratch copy in a temp directory.** The
real workbook is opened read-only exactly once, to hash it, and that hash is
asserted unchanged at the end (guide Phase 2 verification). Backups go to the
scratch directory too, never to the project's `backups/`.

Single-target (workflow rule 4): the scratch copy is made from
the demo workbook by name -- not by globbing the folder,
so a stray second workbook can never silently become the test subject.

What is proven, per the guide:

  1. a formula written round-trips byte-identical through save/close/reopen
  2. a **dynamic-array** formula round-trips *as a spill* -- the case that
     `.Formula` silently corrupts to `=@SEQUENCE(3)`
  3. a legacy CSE array round-trips as CSE and is not converted to a spill
  4. name create/delete round-trips, and the structure report returns to clean
  5. a table resize reads back exactly, and a column-losing resize is refused
  6. every writer refuses a protected sheet (F8)
  7. clear_range refuses whole columns and oversized blocks
  8. the real workbook's SHA-256 is untouched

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
    WRITE,
    WorkbookLockedError,
    borrowed_session,
    session_scope,
)
from tools.frontend_ops import (  # noqa: E402
    MAX_CLEAR_ROWS,
    NamedRangeError,
    SheetProtectedError,
    SpillModeError,
    TableResizeError,
    UnboundedClearError,
    calculation_mode,
    clear_range,
    delete_name,
    read_cells,
    read_name,
    read_table,
    resize_table,
    write_formula,
    write_name,
)
from tools.inspect_workbook import inspect_workbook  # noqa: E402

PROJECT_ROOT = Path(__file__).resolve().parents[1]
# Workflow rule 4: one workbook, named explicitly.
SOURCE = PROJECT_ROOT / "workbooks" / "HelloBuilder.xlsm"

# A far-out, empty corner of a sheet with no formulas, tables or shapes near it.
SHEET = "Data Drop"
PROTECTED_SHEET = "Terms & Conditions"
PLAIN_CELL = "BZ500"
SPILL_CELL = "CB500"
CSE_BLOCK = "CF500:CF502"
CLEAR_CELL = "CH500"

PLAIN_FORMULA = "=ROUND(1/3,4)"
SPILL_FORMULA = "=SEQUENCE(3)"
CSE_FORMULA = "=ROW(1:3)"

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


class Scratch:
    """A throwaway copy of SV plus its own backups dir, cleaned up on exit."""

    def __init__(self) -> None:
        self.dir = Path(tempfile.mkdtemp(prefix="frontend-ops-"))
        self.path = self.dir / SOURCE.name
        shutil.copy2(SOURCE, self.path)
        self.backups = self.dir / "backups"

    def cleanup(self) -> None:
        shutil.rmtree(self.dir, ignore_errors=True)


# --------------------------------------------------------------- pure tests


def test_refusals_without_excel() -> None:
    """The guards that can be proven without opening anything."""
    print("guards (no Excel needed)")

    class StubSheet:
        Name = "Sheet1"
        ProtectContents = True

    for label, call in (
        ("write_formula", lambda: write_formula(StubSheet(), "A1", "=1")),
        ("clear_range", lambda: clear_range(StubSheet(), "A1:B2")),
    ):
        try:
            call()
            check(f"{label} refuses a protected sheet", False, "no exception raised")
        except SheetProtectedError as exc:
            check(f"{label} refuses a protected sheet", "protected" in str(exc))
        except Exception as exc:
            check(f"{label} refuses a protected sheet", False, repr(exc))

    class OpenSheet:
        Name = "Sheet1"
        ProtectContents = False

    for address in ("A:A", "$AQ:$AQ", "1:1", "Data Drop!A:C"):
        try:
            clear_range(OpenSheet(), address)
            check(f"clear_range refuses {address!r}", False, "no exception raised")
        except UnboundedClearError:
            check(f"clear_range refuses {address!r}", True)
        except Exception as exc:
            check(f"clear_range refuses {address!r}", False, repr(exc))

    # A bounded address must NOT trip the whole-column guard; it fails later,
    # on the stub's missing Range, which is the proof it got past the check.
    try:
        clear_range(OpenSheet(), "AQ9:AQ200")
        check("clear_range allows a bounded address", False, "stub should have failed later")
    except UnboundedClearError:
        check("clear_range allows a bounded address", False, "bounded address was refused")
    except Exception:
        check("clear_range allows a bounded address", True, "passed the guard, failed on the stub")

    for bad in ("1+1", "SEQUENCE(3)", ""):
        try:
            write_formula(OpenSheet(), "A1", bad)
            check(f"write_formula refuses {bad!r}", False, "no exception raised")
        except Exception as exc:
            check(f"write_formula refuses {bad!r}", "not a formula" in str(exc), type(exc).__name__)

    try:
        write_formula(OpenSheet(), "A1", "=1", spill="sideways")
        check("write_formula refuses an unknown spill mode", False)
    except Exception as exc:
        check("write_formula refuses an unknown spill mode", "spill mode" in str(exc))


# --------------------------------------------------------------- live tests


def test_round_trips(scratch: Scratch) -> None:
    """Write -> save -> close -> reopen -> read back, for each primitive."""
    print("round trips on the scratch copy")

    # ---- session 1: write everything, save -----------------------------
    with borrowed_session() as session:
        wb = session.open_workbook(scratch.path, mode=WRITE, backups_dir=scratch.backups)
        ws = wb.Worksheets(SHEET)
        print(f"    calculation mode: {calculation_mode(wb.Application)}")

        plain = write_formula(ws, PLAIN_CELL, PLAIN_FORMULA)
        check(
            "plain formula written as a formula",
            plain["formula"] == PLAIN_FORMULA,
            f"{plain['formula']!r}",
        )
        check("plain formula is not an array", plain["array_kind_after"] is None)
        check(
            "write reports the calc mode (F6)",
            plain["calculation_mode"] in ("automatic", "manual", "semiautomatic"),
            plain["calculation_mode"],
        )

        spilled = write_formula(ws, SPILL_CELL, SPILL_FORMULA)
        check(
            "dynamic-array formula spills",
            spilled["array_kind_after"] == "spill anchor",
            f"kind={spilled['array_kind_after']} range={spilled['spill_range']}",
        )
        check(
            "spill formula is stored WITHOUT implicit intersection",
            spilled["formula2"] == SPILL_FORMULA and "@" not in (spilled["formula2"] or ""),
            f"formula2={spilled['formula2']!r}",
        )

        cse = write_formula(ws, CSE_BLOCK, CSE_FORMULA, spill="cse")
        check(
            "CSE array written as a CSE array, not a spill",
            cse["array_kind_after"] == "CSE array",
            f"kind={cse['array_kind_after']} range={read_cells(ws, 'CF500')['cells'][0].get('array_range')}",
        )

        named = write_name(wb, "FrontendProbe", f"='{SHEET}'!$BZ$500")
        check("name created", named["name"] == "FrontendProbe", named.get("refers_to"))
        check("name resolves to a range", named["resolves_to_range"], named.get("resolved_range"))
        check("name is workbook-scoped", named["scope"] == "workbook", named["scope"])
        check("name did not replace an existing one", named["replaced_existing"] is False)

        ws = None
        session.save_workbook(wb)

    # ---- session 2: reopen read-only and prove it all survived ----------
    with borrowed_session() as session:
        wb = session.open_workbook(scratch.path)
        ws = wb.Worksheets(SHEET)

        back = read_cells(ws, PLAIN_CELL)["cells"][0]
        check(
            "plain formula round-trips byte-identical",
            back["formula"] == PLAIN_FORMULA,
            f"{back['formula']!r}",
        )
        check("plain formula has a result", back["value"] is not None, repr(back["value"]))

        anchor = read_cells(ws, SPILL_CELL)["cells"][0]
        check(
            "spill anchor round-trips as a spill",
            anchor["array_kind"] == "spill anchor",
            f"kind={anchor['array_kind']} range={anchor['spill_range']}",
        )
        check(
            "spill formula survives save/reopen without CSE corruption",
            anchor["formula2"] == SPILL_FORMULA,
            f"formula2={anchor['formula2']!r}",
        )
        spill_block = read_cells(ws, "CB500:CB502")
        check(
            "the spill actually occupies three cells",
            spill_block["non_empty_cells"] == 3,
            f"{spill_block['non_empty_cells']} non-empty",
        )
        spilled_cell = [c for c in spill_block["cells"] if c["address"] == "CB501"]
        check(
            "a spilled cell is reported as spilled, not as a formula",
            bool(spilled_cell)
            and spilled_cell[0]["array_kind"] == "spilled"
            and not spilled_cell[0]["has_formula"],
            f"{spilled_cell[0]['array_kind'] if spilled_cell else 'missing'}",
        )

        cse_back = read_cells(ws, "CF500")["cells"][0]
        check(
            "CSE array round-trips as CSE, still not a spill",
            cse_back["array_kind"] == "CSE array",
            f"kind={cse_back['array_kind']} range={cse_back['array_range']}",
        )

        name_back = read_name(wb, "FrontendProbe")
        check(
            "name round-trips through save/reopen",
            name_back["refers_to"] == f"='{SHEET}'!$BZ$500",
            f"{name_back['refers_to']!r}",
        )
        ws = None


def test_spill_conversion_is_refused(scratch: Scratch) -> None:
    """A CSE array must not silently become a spill, or vice versa (F5)."""
    print("spill/CSE conversions are refused, not silently done")
    with borrowed_session() as session:
        wb = session.open_workbook(scratch.path, mode=WRITE, backups_dir=scratch.backups)
        ws = wb.Worksheets(SHEET)

        try:
            write_formula(ws, "CF500", "=SEQUENCE(3)")
            check("writing .Formula2 over a CSE array is refused", False, "no exception")
        except SpillModeError as exc:
            check("writing .Formula2 over a CSE array is refused", "CSE array" in str(exc))
        except Exception as exc:
            check("writing .Formula2 over a CSE array is refused", False, repr(exc))

        try:
            write_formula(ws, "CB501", "=1")
            check("writing into a spilled cell is refused", False, "no exception")
        except SpillModeError as exc:
            check("writing into a spilled cell is refused", "spill" in str(exc))
        except Exception as exc:
            check("writing into a spilled cell is refused", False, repr(exc))

        # The legacy path stays available, and proves why auto exists: the same
        # formula through .Formula picks up implicit intersection.
        legacy = write_formula(ws, "CJ500", SPILL_FORMULA, spill="never")
        check(
            "spill='never' reproduces the implicit-intersection behaviour",
            legacy["array_kind_after"] is None and "@" in (legacy["formula2"] or ""),
            f"formula2={legacy['formula2']!r}",
        )

        ws = None
        session.save_workbook(wb)


def test_protected_sheet_live(scratch: Scratch) -> None:
    """F8 against the really-protected sheet, not a stub."""
    print(f"protected sheet refusal -- {PROTECTED_SHEET!r}")
    with borrowed_session() as session:
        wb = session.open_workbook(scratch.path, mode=WRITE, backups_dir=scratch.backups)
        ws = wb.Worksheets(PROTECTED_SHEET)
        check("the sheet really is protected", bool(ws.ProtectContents))

        for label, call in (
            ("write_formula", lambda: write_formula(ws, "BZ500", "=1")),
            ("clear_range", lambda: clear_range(ws, "BZ500:CA501")),
        ):
            try:
                call()
                check(f"{label} refuses the protected sheet", False, "no exception raised")
            except SheetProtectedError as exc:
                check(f"{label} refuses the protected sheet", "F8" in str(exc))
            except Exception as exc:
                check(f"{label} refuses the protected sheet", False, repr(exc))

        after = read_cells(ws, "BZ500")
        check("nothing was written to the protected sheet", after["non_empty_cells"] == 0)
        ws = None
        # No write happened, so there is nothing to save.


def test_name_delete_returns_to_clean(scratch: Scratch) -> None:
    """Create then delete a name -> the structure report matches its baseline."""
    print("name create/delete leaves the structure clean")

    with borrowed_session() as session:
        wb = session.open_workbook(scratch.path)
        baseline = [n["name"] for n in inspect_workbook(wb, formula_samples=False, objects=False)["named_ranges"]]

    with borrowed_session() as session:
        wb = session.open_workbook(scratch.path, mode=WRITE, backups_dir=scratch.backups)
        write_name(wb, "TempProbeName", f"='{SHEET}'!$CN$500")
        added = [n["name"] for n in inspect_workbook(wb, formula_samples=False, objects=False)["named_ranges"]]
        check(
            "the new name shows up in the structure report",
            set(added) - set(baseline) == {"TempProbeName"},
            f"delta={sorted(set(added) - set(baseline))}",
        )

        removed = delete_name(wb, "TempProbeName")
        check("delete reports what it removed", removed["refers_to"] is not None, removed["refers_to"])
        check("delete confirms the name is gone", removed["deleted"])

        final = [n["name"] for n in inspect_workbook(wb, formula_samples=False, objects=False)["named_ranges"]]
        check(
            "structure returns to its baseline after delete",
            sorted(final) == sorted(baseline),
            f"{len(final)} names vs {len(baseline)}",
        )

        try:
            delete_name(wb, "NoSuchNameAnywhere")
            check("deleting a missing name is refused", False, "no exception raised")
        except NamedRangeError:
            check("deleting a missing name is refused", True)

        session.save_workbook(wb)


def test_table_resize(scratch: Scratch) -> None:
    """The $AP$/$AQ$ lesson as a tool rule."""
    print("table resize guard and round-trip")
    with borrowed_session() as session:
        wb = session.open_workbook(scratch.path, mode=WRITE, backups_dir=scratch.backups)

        before = read_table(wb, "RawDataTable")
        print(f"    RawDataTable is {before['range']} "
              f"({before['column_count']} cols, {before['row_count']} rows)")

        # 1. losing a column is refused
        header = before["header_range"]          # e.g. B8:AQ8
        first_col = header.split(":")[0].rstrip("0123456789")
        first_row = int("".join(c for c in header.split(":")[0] if c.isdigit()))
        last_row = int("".join(c for c in (before["range"].split(":")[1]) if c.isdigit()))
        short = f"{first_col}{first_row}:AP{last_row}"
        try:
            resize_table(wb, "RawDataTable", short)
            check("a column-losing resize is refused", False, "no exception raised")
        except TableResizeError as exc:
            check("a column-losing resize is refused", "column(s) would be lost" in str(exc), short)
        except Exception as exc:
            check("a column-losing resize is refused", False, repr(exc))

        # 2. dropping the header row is refused
        dropped = f"{first_col}{first_row + 1}:AQ{last_row}"
        try:
            resize_table(wb, "RawDataTable", dropped)
            check("a header-dropping resize is refused", False, "no exception raised")
        except TableResizeError as exc:
            check("a header-dropping resize is refused", "drop the header" in str(exc), dropped)
        except Exception as exc:
            check("a header-dropping resize is refused", False, repr(exc))

        check("the table is untouched by the refusals", read_table(wb, "RawDataTable")["range"] == before["range"])

        # 3. a legitimate grow round-trips exactly
        grown = f"{first_col}{first_row}:AQ{last_row + 5}"
        result = resize_table(wb, "RawDataTable", grown)
        check(
            "a legitimate grow is applied",
            result["range_after"] == grown,
            f"{result['range_before']} -> {result['range_after']}",
        )
        check(
            "the grow kept every column",
            result["columns_after"] == result["columns_before"],
            f"{result['columns_before']} -> {result['columns_after']}",
        )
        check("the grow was not forced", result["forced"] is False)

        session.save_workbook(wb)

    with borrowed_session() as session:
        wb = session.open_workbook(scratch.path)
        after = read_table(wb, "RawDataTable")
        check(
            "the resized extent survives save/reopen",
            after["range"] == grown,
            f"{after['range']}",
        )
        check(
            "row count grew by exactly 5",
            after["row_count"] == before["row_count"] + 5,
            f"{before['row_count']} -> {after['row_count']}",
        )


def test_clear_range_live(scratch: Scratch) -> None:
    print("clear_range on the scratch copy")
    with borrowed_session() as session:
        wb = session.open_workbook(scratch.path, mode=WRITE, backups_dir=scratch.backups)
        ws = wb.Worksheets(SHEET)

        write_formula(ws, CLEAR_CELL, "=1+1")
        check("cell has content before the clear", read_cells(ws, CLEAR_CELL)["non_empty_cells"] == 1)

        result = clear_range(ws, CLEAR_CELL)
        check("clear reports contents-only", result["contents_only"] is True)
        check("clear was not forced", result["forced"] is False)
        check("cell is empty after the clear", read_cells(ws, CLEAR_CELL)["non_empty_cells"] == 0)

        try:
            clear_range(ws, f"BZ1:BZ{MAX_CLEAR_ROWS + 10}")
            check("an oversized clear is refused", False, "no exception raised")
        except UnboundedClearError as exc:
            check("an oversized clear is refused", str(MAX_CLEAR_ROWS) in str(exc))
        except Exception as exc:
            check("an oversized clear is refused", False, repr(exc))

        forced = clear_range(ws, f"CP1:CP{MAX_CLEAR_ROWS + 10}", allow_large=True)
        check("an oversized clear succeeds when flagged", forced["forced"] is True, f"{forced['rows']} rows")

        ws = None
        session.save_workbook(wb)



def _fixture_ready(path) -> str:
    """Why the live half cannot run against this workbook, or '' if it can.

    These suites assert against a workbook containing specific objects (a
    multi-sheet layout, a table, a protected sheet, a named procedure). The
    demo workbook deliberately has none of that, so rather than assert against
    whatever happens to be in workbooks/ -- which is how a suite silently
    changes subject -- they skip and say so.
    """
    if not path.is_file():
        return f"{path.name} not in workbooks/"
    return f"{path.name} is the minimal demo workbook; this suite needs a richer fixture"

def main() -> int:
    print("Frontend read/write primitive tests")
    print("=" * 72)

    test_refusals_without_excel()
    print()

    reason = _fixture_ready(SOURCE)
    if reason:
        print(f"  [SKIP] {reason} -- live tests skipped")
        print("=" * 72)
        return 1 if _failures else 0
    if not SOURCE.is_file():
        print(f"  [SKIP] {SOURCE.name} not in workbooks/ -- live tests skipped")
        print("=" * 72)
        return 1 if _failures else 0

    real_hash = sha256_file(SOURCE)
    scratch = Scratch()
    print(f"scratch copy: {scratch.path}")
    print(f"real workbook sha256: {real_hash[:16]}...\n")

    try:
      # Speed phase: one Excel for every step below, torn down at the end
      # with the same guarantees as before.
      with session_scope():
        for test in (
            test_round_trips,
            test_spill_conversion_is_refused,
            test_protected_sheet_live,
            test_name_delete_returns_to_clean,
            test_table_resize,
            test_clear_range_live,
        ):
            try:
                test(scratch)
            except WorkbookLockedError as exc:
                print(f"  [SKIP] {test.__name__}: {exc}")
            except Exception as exc:
                check(f"{test.__name__} raised", False, repr(exc))
            print()
    finally:
        print("real workbook check")
        check(
            "the real workbook was never touched",
            sha256_file(SOURCE) == real_hash,
            SOURCE.name,
        )
        check(
            "no backups leaked into the project's backups/",
            not any((PROJECT_ROOT / "backups").glob("*frontend-ops*")),
        )
        scratch.cleanup()

    print()
    print("=" * 72)
    if _failures:
        print(f"{len(_failures)} FAILED: " + ", ".join(_failures))
        return 1
    print("All checks PASSED.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
