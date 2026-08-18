"""Tests for tools/inspect_objects.py (frontend guide Phase 1 verification).

Runnable as a plain script:

    .venv\\Scripts\\python.exe tests\\test_inspect_objects.py

Two halves, matching tests/test_inspect.py:

* **Pure tests** -- OnAction parsing, the enum maps, the error-value filter,
  the property-vs-method resolver, group recursion and redaction, all driven by
  stubs. No Excel needed; these always run. The stubs are how the *failure*
  paths get exercised at all -- a real Excel never hands back a shape whose
  ``Shapes`` collection refuses to iterate.
* **Live tests** -- run against a workbook in ``workbooks/`` when one with the
  needed objects is present: every wired button with its OnAction, pivot
  recipes, and OFFSET-name chart series. Skipped (not failed) otherwise -- the
  demo workbook is deliberately minimal, and a suite that asserts against
  whatever happens to be present is a suite that silently changes subject.

Exit code 0 if every check passes, 1 otherwise.
"""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.excel_session import ExcelSession, WorkbookLockedError  # noqa: E402
from tools.inspect_objects import (  # noqa: E402
    COM_ERROR_VALUE_FLOOR,
    MSO_SHAPE_TYPES,
    XL_CONSOLIDATION_FUNCTION,
    XL_PIVOT_ORIENTATION,
    _flag,
    _member,
    _number,
    _text,
    _walk_shapes,
    inspect_objects,
    list_shapes,
    parse_on_action,
    redact_objects,
    summarise_objects,
)

WORKBOOK = Path(__file__).resolve().parents[1] / "workbooks" / "HelloBuilder.xlsm"

# The frontend guide's verification target: the sheets whose buttons must all
# appear, and one known OnAction on each to spot-check against Assign Macro.
# Sheets whose buttons must all appear, and one known OnAction on each to
# spot-check against Excel's own Assign Macro dialog. Populate this for your
# own workbook to enable the live half.
EXPECTED_BUTTONS: dict[str, str] = {}

_failures: list[str] = []


def check(label: str, condition: bool, detail: str = "") -> None:
    status = "PASS" if condition else "FAIL"
    print(f"  [{status}] {label}" + (f" -- {detail}" if detail else ""))
    if not condition:
        _failures.append(label)


# ------------------------------------------------------------------- stubs


class StubShape:
    """A shape that answers only what it is given; everything else raises.

    Mirrors real COM behaviour, where most members raise on the wrong kind of
    shape (``FormControlType`` on a text box, ``ControlFormat`` on a group).
    """

    def __init__(self, name, shape_type, on_action="", children=None, **extra):
        self.Name = name
        self.Type = shape_type
        self.OnAction = on_action
        self._children = children or []
        for key, value in extra.items():
            setattr(self, key, value)

    @property
    def GroupItems(self):
        return self._children

    def __getattr__(self, item):  # only reached for members not set above
        raise AttributeError(f"{item} not supported on this shape")


class StubBoundMethod:
    """Stands in for an unresolvable COM member, which pywin32 hands back as a
    bound method rather than raising. ``str()`` of one is junk, not text."""

    def __call__(self):
        raise RuntimeError("member not found")


class StubNode:
    def __init__(self, **kwargs):
        for key, value in kwargs.items():
            setattr(self, key, value)


class StubCallableNode:
    """A member that must be *called* before its contents are reachable --
    ``TextFrame.Characters`` and ``PivotTable.PivotFields`` both behave this way."""

    def __init__(self, result):
        self._result = result

    def __call__(self):
        return self._result

    def __getattr__(self, item):
        raise AttributeError(item)


# ------------------------------------------------------------- pure tests


def test_parse_on_action() -> None:
    print("parse_on_action")
    cases = [
        (
            "'Book.xlsm'!Plotting.Get_Stock_Data",
            {"procedure": "Get_Stock_Data", "module": "Plotting"},
        ),
        (
            "'Book.xlsm'!CopyPastedata",
            {"procedure": "CopyPastedata", "module": None},
        ),
        ("Sheet1.DoThing", {"procedure": "DoThing", "module": "Sheet1"}),
        ("BareMacro", {"procedure": "BareMacro", "module": None}),
    ]
    for raw, expected in cases:
        parsed = parse_on_action(raw)
        check(
            f"procedure from {raw!r}",
            parsed.get("on_action_procedure") == expected["procedure"],
            f"got {parsed.get('on_action_procedure')!r}",
        )
        check(
            f"module from {raw!r}",
            parsed.get("on_action_module") == expected["module"],
            f"got {parsed.get('on_action_module')!r}",
        )

    check("empty OnAction yields no keys", parse_on_action("") == {})
    check("None OnAction yields no keys", parse_on_action(None) == {})


def test_guarded_readers() -> None:
    print("guarded readers")
    node = StubNode(Good="text", Number=42.0, Fraction=1.5, Flagged=-1, Broken=StubBoundMethod())

    check("_text reads a string", _text(node, "Good") == "text")
    check("_text on a missing member is None", _text(node, "Nope") is None)
    check(
        "_text rejects an unresolvable member (bound method)",
        _text(node, "Broken") is None,
        "str() of one is '<bound method ...>', which must never reach the report",
    )
    check("_flag rejects an unresolvable member", _flag(node, "Broken") is None)
    check("_flag coerces Excel's -1 to True", _flag(node, "Flagged") is True)

    check("_number returns an int for a whole float", _number(node, "Number") == 42)
    check("_number keeps fractions", _number(node, "Fraction") == 1.5)

    # A hidden PivotField's Position is the error value -2146826246, returned
    # as a number rather than raised.
    err = StubNode(Position=-2146826246)
    check(
        "_number filters Excel's in-band error values",
        _number(err, "Position") is None,
        f"floor is {COM_ERROR_VALUE_FLOOR}",
    )


def test_member_resolution() -> None:
    print("property-vs-method resolution")
    text_range = StubNode(Text="Get Stock Data")

    as_property = StubNode(TextFrame2=StubNode(TextRange=text_range))
    check(
        "_member resolves a plain property",
        _member(as_property.TextFrame2, "TextRange", "Text") is text_range,
    )

    as_method = StubNode(TextFrame=StubCallableNode(StubNode(Characters=text_range)))
    resolved = _member(as_method, "TextFrame", "Characters")
    check("_member calls a member that must be called", resolved is not None)
    check(
        "_member reaches the probe through the call",
        resolved is not None and getattr(resolved, "Characters", None) is text_range,
    )

    check("_member on a missing member is None", _member(as_method, "Nope", "Text") is None)


def test_group_recursion() -> None:
    print("group recursion")
    # Data Drop's real shape: two top-level shapes, eleven wired buttons, all
    # of them inside Group 2 and invisible to ws.Shapes.
    button = StubShape("Rounded Rectangle 5", 1, "'Book.xlsb'!CopyPastedata")
    inner_group = StubShape("Inner", 6, children=[StubShape("Deep", 1, "'Book.xlsb'!Deeper")])
    group = StubShape("Group 2", 6, children=[button, inner_group])
    found: list[dict] = []
    _walk_shapes([StubShape("TextBox 8", 17), group], found, container="", depth=0)

    names = [f["name"] for f in found]
    check("top-level shapes found", "TextBox 8" in names and "Group 2" in names)
    check("grouped shape found", "Rounded Rectangle 5" in names, f"{len(found)} shapes total")
    check("nested-group shape found", "Deep" in names)

    deep = next(f for f in found if f["name"] == "Deep")
    check("container path records the nesting", deep["container"] == "Group 2/Inner/", deep["container"])
    check("depth records the nesting", deep["depth"] == 2)
    check(
        "grouped button keeps its OnAction",
        next(f for f in found if f["name"] == "Rounded Rectangle 5")["on_action_procedure"]
        == "CopyPastedata",
    )

    # Shape names are not unique -- Dashboard has two shapes called TagsOff --
    # so index + container is what identifies one.
    twins: list[dict] = []
    _walk_shapes(
        [StubShape("TagsOff", 1, "'B'!Hide"), StubShape("TagsOff", 1, "'B'!Clear")],
        twins,
        container="",
        depth=0,
    )
    check(
        "duplicate shape names are distinguished by index",
        [t["index"] for t in twins] == [1, 2]
        and [t["on_action_procedure"] for t in twins] == ["Hide", "Clear"],
    )


def test_walk_is_defensive() -> None:
    print("defensive walk")
    found: list[dict] = []
    _walk_shapes(None, found, container="", depth=0)
    check("a missing Shapes collection is not an error", found == [])

    class Unwalkable:
        def __iter__(self):
            raise RuntimeError("collection unreadable")

    _walk_shapes(Unwalkable(), found, container="", depth=0)
    check("an unreadable Shapes collection is not an error", found == [])

    # A group that contains itself would recurse forever without the depth cap.
    looping = StubShape("Loop", 6)
    looping._children = [looping]
    deep: list[dict] = []
    _walk_shapes([looping], deep, container="", depth=0)
    check("self-referential group stops at the depth cap", 0 < len(deep) < 100, f"{len(deep)} shapes")


def test_enums() -> None:
    print("enum maps")
    check("msoGroup is 6", MSO_SHAPE_TYPES[6] == "group")
    check("msoFormControl is 8", MSO_SHAPE_TYPES[8] == "form control")
    check("msoSlicer is 25", MSO_SHAPE_TYPES[25] == "slicer")
    check("xlSum is -4157", XL_CONSOLIDATION_FUNCTION[-4157] == "Sum")
    check("xlCount is -4112", XL_CONSOLIDATION_FUNCTION[-4112] == "Count")
    check("xlAverage is -4106", XL_CONSOLIDATION_FUNCTION[-4106] == "Average")
    check("orientation 4 is data", XL_PIVOT_ORIENTATION[4] == "data")


def test_redaction() -> None:
    print("redaction")
    report = {
        "slicer_caches": [
            {
                "name": "Slicer_AccCode",
                "source_field": "AccCode",
                "items": [{"name": "ITEM-A", "selected": True}],
                "item_count": 2,
                "selected_count": 2,
                "filtered": False,
                "pivot_tables": ["MetricsPivot"],
            }
        ],
        "pivot_tables": [
            {
                "name": "ClosedTrades",
                "refresh_date": "2026-08-16 23:50:32",
                "cache_record_count": 492,
                "source_data": "RawDataTable",
                "filter_fields": [{"name": "Position", "current_page": "Closed"}],
                "data_fields": [{"name": "P&L", "function": "Sum"}],
                "calculated_fields": [{"name": "TV", "formula": "=0.5*Volume"}],
            }
        ],
        "charts": [
            {
                "name": "Stock Chart",
                "title": "ACME - 14/8/2026",
                "series": [{"formula": "=SERIES(Plotting!$AP$3,,,1)"}],
            }
        ],
    }
    redact_objects(report)

    cache = report["slicer_caches"][0]
    check("slicer items are redacted", cache["items"] == "<redacted>")
    check("slicer item count is redacted", cache["item_count"] == "<redacted>")
    check("slicer filtered flag survives", cache["filtered"] is False)
    check("slicer source field survives", cache["source_field"] == "AccCode")
    check("slicer -> pivot graph survives", cache["pivot_tables"] == ["MetricsPivot"])

    pivot = report["pivot_tables"][0]
    check("pivot refresh date is redacted", pivot["refresh_date"] == "<redacted>")
    check("pivot record count is redacted", pivot["cache_record_count"] == "<redacted>")
    check("pivot filter selection is redacted", pivot["filter_fields"][0]["current_page"] == "<redacted>")
    check("pivot source survives", pivot["source_data"] == "RawDataTable")
    check("pivot recipe survives", pivot["data_fields"][0]["function"] == "Sum")
    check("calculated field formula survives", pivot["calculated_fields"][0]["formula"] == "=0.5*Volume")

    chart = report["charts"][0]
    check("chart title is redacted", chart["title"] == "<redacted>")
    check("series formula survives", chart["series"][0]["formula"].startswith("=SERIES("))


def test_summary() -> None:
    print("summary")
    objects = {
        "shapes_by_sheet": {
            "Data Drop": [
                {"name": "TextBox 8", "depth": 0, "shape_type": "text box"},
                {
                    "name": "Rounded Rectangle 5",
                    "depth": 1,
                    "shape_type": "auto shape",
                    "on_action": "'B'!CopyPastedata",
                    "on_action_procedure": "CopyPastedata",
                },
            ]
        },
        "pivot_tables": [{"calculated_fields": [{"name": "TV"}]}],
        "slicer_caches": [{"slicers": [{"name": "AccCode"}, {"name": "AccCode 1"}]}],
        "charts": [{"series_count": 7}, {"series_count": 1}],
    }
    summary = summarise_objects(objects)
    check("shape total counted", summary["shapes"] == 2)
    check("grouped shapes counted", summary["shapes_grouped"] == 1)
    check("wired shapes counted", summary["shapes_with_on_action"] == 1)
    check("OnAction procedure index built", summary["on_action_procedures"] == ["CopyPastedata"])
    check("slicers counted across caches", summary["slicers"] == 2)
    check("chart series summed", summary["chart_series"] == 8)


# ------------------------------------------------------------- live tests


def test_live_objects() -> None:
    print(f"live objects -- {WORKBOOK.name}")
    if not WORKBOOK.is_file() or not EXPECTED_BUTTONS:
        print("  [SKIP] no workbook with a populated EXPECTED_BUTTONS map")
        return

    try:
        with ExcelSession() as session:
            wb = session.open_workbook(WORKBOOK)
            objects = inspect_objects(wb)
            summary = summarise_objects(objects)

            shapes_by_sheet = objects["shapes_by_sheet"]

            # Guide verification 1: every button on Data Drop / Plotting /
            # Dashboard appears with its OnAction.
            for sheet, expected in EXPECTED_BUTTONS.items():
                shapes = shapes_by_sheet.get(sheet, [])
                wired = [s for s in shapes if s.get("on_action")]
                targets = {
                    f"{s['on_action_module']}.{s['on_action_procedure']}"
                    if s.get("on_action_module")
                    else s["on_action_procedure"]
                    for s in wired
                }
                check(
                    f"{sheet}: buttons found with OnAction",
                    len(wired) >= 10,
                    f"{len(wired)} wired of {len(shapes)} shapes",
                )
                check(f"{sheet}: {expected} is wired to a shape", expected in targets)

            check(
                "grouped buttons are reached (Data Drop has none at top level)",
                all(s["depth"] > 0 for s in shapes_by_sheet["Data Drop"] if s.get("on_action")),
                "every Data Drop button lives inside Group 2",
            )

            # Guide verification 2: DashboardPivots' full recipes.
            dashboard_pivots = [p for p in objects["pivot_tables"] if p["sheet"] == "DashboardPivots"]
            check("DashboardPivots pivots found", len(dashboard_pivots) >= 30, f"{len(dashboard_pivots)}")
            check(
                "every DashboardPivots pivot names its source",
                all(p.get("source_data") for p in dashboard_pivots),
            )
            check(
                "every DashboardPivots pivot has a placed field list",
                all(
                    p.get("row_fields") or p.get("column_fields") or p.get("data_fields")
                    for p in dashboard_pivots
                ),
            )
            check(
                "data fields carry their aggregation",
                all(
                    f.get("function")
                    for p in dashboard_pivots
                    for f in p.get("data_fields", [])
                ),
            )

            # Guide verification 3: Plotting's OFFSET-name chart series.
            plotting = [c for c in objects["charts"] if c["sheet"] == "Plotting"]
            offset_bound = [
                s
                for c in plotting
                for s in c["series"]
                if s.get("formula") and "Time_start_D_Range" in s["formula"]
            ]
            check("Plotting charts found", len(plotting) >= 5, f"{len(plotting)} charts")
            check(
                "OFFSET-name series bindings captured",
                len(offset_bound) >= 9,
                f"{len(offset_bound)} series bound to the scroll-bar names",
            )

            # Slicers resolve to the pivots they drive.
            caches = objects["slicer_caches"]
            check("slicer caches found", len(caches) >= 25, f"{len(caches)} caches")
            check(
                "slicer caches resolve their pivots",
                any((c.get("pivot_table_count") or 0) > 1 for c in caches),
            )
            check(
                "one cache surfaces on more than one sheet",
                any(len({s.get("sheet") for s in c.get("slicers", [])}) > 1 for c in caches),
                "Slicer_AccCode appears on Dashboard and Settings",
            )

            check(
                "summary counts agree with the inventory",
                summary["shapes"]
                == sum(len(v) for v in shapes_by_sheet.values()),
            )
    except WorkbookLockedError as exc:
        print(f"  [SKIP] workbook is open in Excel -- {exc}")
        return


def test_live_shapes_helper() -> None:
    """list_shapes(ws) must see more than ws.Shapes.Count on a grouped sheet."""
    print("live list_shapes vs Shapes.Count")
    if not WORKBOOK.is_file() or not EXPECTED_BUTTONS:
        print("  [SKIP] no workbook with a populated EXPECTED_BUTTONS map")
        return
    try:
        with ExcelSession() as session:
            wb = session.open_workbook(WORKBOOK)
            ws = wb.Worksheets("Data Drop")
            top_level = int(ws.Shapes.Count)
            recursive = list_shapes(ws)
            ws = None
            check(
                "recursion finds shapes ws.Shapes cannot",
                len(recursive) > top_level,
                f"Shapes.Count={top_level}, recursive={len(recursive)}",
            )
    except WorkbookLockedError as exc:
        print(f"  [SKIP] workbook is open in Excel -- {exc}")
        return


def main() -> int:
    print("Frontend object inspector tests")
    print("=" * 72)
    for test in (
        test_parse_on_action,
        test_guarded_readers,
        test_member_resolution,
        test_group_recursion,
        test_walk_is_defensive,
        test_enums,
        test_redaction,
        test_summary,
        test_live_objects,
        test_live_shapes_helper,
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
