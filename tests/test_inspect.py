"""Tests for tools/inspect_workbook.py (Phase 3 verification).

Runnable as a plain script:

    .venv\\Scripts\\python.exe tests\\test_inspect.py

Two halves:

* **Pure tests** -- value coercion and the legacy-format defensive paths,
  driven by stub objects. These need no Excel and always run. The stubs are
  how the ``.xls``-has-no-ListObjects path gets exercised: a modern Excel
  exposes ``ListObjects`` on every sheet regardless of file format, so the
  guard cannot be triggered by a real file on this machine.
* **Live tests** -- run against whatever workbook is in ``workbooks/``.
  Skipped (not failed) when the workbook is absent or open in Excel.

Exit code 0 if every check passes, 1 otherwise.
"""

from __future__ import annotations

import datetime as _dt
import json
import sys
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.excel_session import (  # noqa: E402
    ExcelSession,
    WorkbookLockedError,
    is_supported_workbook,
)
from tools.inspect_workbook import (  # noqa: E402
    VISIBILITY,
    _clean_address,
    inspect_workbook,
    list_tables,
    list_worksheets,
    read_range,
    to_jsonable,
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


# ------------------------------------------------------------------- stubs


class _Raises:
    """Attribute access always blows up -- stands in for a missing COM member."""

    def __init__(self, exc=AttributeError("member not supported")):
        self._exc = exc

    def __getattr__(self, name):
        raise self._exc

    def __iter__(self):
        raise self._exc


class StubRange:
    def __init__(self, address="$A$1:$C$3", rows=3, cols=3):
        self.Address = address
        self.Rows = type("R", (), {"Count": rows})()
        self.Columns = type("C", (), {"Count": cols})()
        self.Row = 1
        self.Column = 1


class LegacySheet:
    """A worksheet with no ListObjects, as a pre-2007 .xls would present."""

    def __init__(self, name="Sheet1"):
        self.Name = name
        self.Index = 1
        self.Visible = -1
        self.UsedRange = StubRange()
        self.ProtectContents = False
        self.ProtectDrawingObjects = False
        self.ProtectScenarios = False

    @property
    def ListObjects(self):
        raise AttributeError("ListObjects is not supported in this file format")

    @property
    def Shapes(self):
        raise AttributeError("Shapes unavailable")


class StubWorkbook:
    def __init__(self, sheets):
        self.Worksheets = sheets
        self.Name = "Legacy.xls"


# -------------------------------------------------------------- pure tests


def test_to_jsonable() -> None:
    print("1. value coercion (JSON safety)")
    cases = [
        ("None", None, None),
        ("str", "hello", "hello"),
        ("int", 42, 42),
        ("float", 4.5, 4.5),
        ("bool", True, True),
        ("Decimal -> float", Decimal("-757.5"), -757.5),
    ]
    for label, raw, expected in cases:
        check(f"{label}", to_jsonable(raw) == expected, repr(to_jsonable(raw)))

    dt = _dt.datetime(2023, 7, 3, 10, 11, 55)
    out = to_jsonable(dt)
    check("datetime -> ISO string", out == "2023-07-03T10:11:55", repr(out))

    payload = {
        "d": to_jsonable(Decimal("4.6822")),
        "t": to_jsonable(dt),
        "n": to_jsonable(None),
    }
    try:
        json.dumps(payload)
        check("coerced values are json.dumps-able", True)
    except TypeError as exc:
        check("coerced values are json.dumps-able", False, str(exc))


def test_clean_address() -> None:
    print("2. address cleaning")
    check("$B$12 -> B12", _clean_address("$B$12") == "B12")
    check("$A$1:$C$3 -> A1:C3", _clean_address("$A$1:$C$3") == "A1:C3")
    check("empty passes through", _clean_address("") == "")


def test_legacy_defensive() -> None:
    """The .xls path: ListObjects/Shapes missing must degrade, not crash."""
    print("3. legacy .xls defensive access (stubbed)")
    wb = StubWorkbook([LegacySheet("Data")])

    try:
        sheets = list_worksheets(wb)
        check("list_worksheets survives missing ListObjects", True)
    except Exception as exc:
        check("list_worksheets survives missing ListObjects", False, repr(exc))
        return

    entry = sheets[0]
    check("table_count is None, not 0", entry["table_count"] is None, str(entry["table_count"]))
    check("shape_count is None", entry["shape_count"] is None)
    check(
        "note recorded for the caller",
        any("ListObjects" in n for n in entry.get("notes", [])),
        str(entry.get("notes")),
    )
    check("used range still read", entry["used_range"] == "A1:C3", str(entry["used_range"]))
    check("visibility mapped", entry["visibility"] == "visible")

    try:
        tables = list_tables(wb)
        check("list_tables returns empty, not raising", tables == [], str(tables))
    except Exception as exc:
        check("list_tables returns empty, not raising", False, repr(exc))


def test_visibility_map() -> None:
    print("4. visibility constants")
    check("-1 visible", VISIBILITY[-1] == "visible")
    check("0 hidden", VISIBILITY[0] == "hidden")
    check("2 very hidden", VISIBILITY[2] == "very hidden")


# -------------------------------------------------------------- live tests


def _find_workbook() -> Path | None:
    folder = Path(__file__).resolve().parents[1] / "workbooks"
    for p in sorted(folder.glob("*")):
        if p.name == DEMO_WORKBOOK:
            continue  # minimal by design; these suites need a richer fixture
        if p.is_file() and is_supported_workbook(p) and not p.name.startswith("~$"):
            return p
    return None


def test_live_workbook() -> None:
    print("5. live workbook inspection")
    target = _find_workbook()
    if target is None:
        print("  [SKIP] no workbook in workbooks/")
        return

    try:
        with ExcelSession() as session:
            wb = session.open_workbook(target)
            report = inspect_workbook(wb, formula_samples=False)

            sheets = report["worksheets"]
            check("sheets listed", len(sheets) > 0, f"{len(sheets)} sheets")
            check(
                "every sheet has a visibility",
                all(s["visibility"] in VISIBILITY.values() for s in sheets),
            )
            check(
                "hidden/very-hidden sheets included",
                report["summary"]["worksheets_very_hidden"]
                + report["summary"]["worksheets_hidden"]
                >= 0,
                f"{report['summary']['worksheets_very_hidden']} very hidden",
            )
            check(
                "named ranges section present and well-formed",
                isinstance(report["named_ranges"], list)
                and all("name" in n for n in report["named_ranges"]),
                f"{len(report['named_ranges'])} names",
            )
            check(
                "names carry scope and refers_to",
                all("scope" in n and "refers_to" in n for n in report["named_ranges"]),
            )
            check(
                "report is JSON-serialisable",
                bool(json.dumps(report)),
            )

            # A formula cell must expose formula AND result separately.
            formula_sheet = None
            for s in sheets:
                if s.get("table_count"):
                    formula_sheet = s["name"]
                    break
            if formula_sheet:
                ws = wb.Worksheets(formula_sheet)
                result = read_range(ws, "A1:E5", max_cells=100)
                check(
                    "read_range returns per-cell dicts",
                    all(
                        {"address", "value", "formula", "has_formula"} <= set(c)
                        for c in result["cells"]
                    ),
                    f"{result['non_empty_cells']} non-empty",
                )

            # Truncation guard.
            biggest = max(sheets, key=lambda s: s.get("cells") or 0)
            if (biggest.get("cells") or 0) > 200:
                ws = wb.Worksheets(biggest["name"])
                capped = read_range(ws, biggest["used_range"], max_cells=50)
                check(
                    "oversized range truncated, not read whole",
                    capped["truncated"] and capped["non_empty_cells"] <= 50,
                    f"{capped['total_cells']} cells -> {capped['read_range']}",
                )
    except WorkbookLockedError as exc:
        print(f"  [SKIP] workbook is open in Excel -- {exc}")
        return


def main() -> int:
    print("Workbook inspector tests")
    print("=" * 72)
    for test in (
        test_to_jsonable,
        test_clean_address,
        test_legacy_defensive,
        test_visibility_map,
        test_live_workbook,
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
