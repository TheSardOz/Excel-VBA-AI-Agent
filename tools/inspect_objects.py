"""Read-only inspection of the workbook's *objects*: shapes, pivots, slicers, charts.

Frontend guide Phase 1. This is the half of the frontend the earlier audits
could not see: the buttons and their ``OnAction`` wiring, the pivot recipes,
the slicer cache graph, and the chart series bindings.

Like :mod:`tools.inspect_workbook`, every function takes an already-open
workbook handle from :class:`tools.excel_session.ExcelSession` and only reads.
Nothing here writes, saves, refreshes or recalculates -- refreshing a pivot or
a slicer *is* a write, so the collections are read as they stand.

COM rules this module was built against (all found on a real workbook, all
recorded in CLAUDE.md "Frontend object quirks"):

* **``Shapes`` is top-level only.** A grouped button is invisible to
  ``ws.Shapes``; it lives in ``shape.GroupItems``. One real sheet reported 2
  and held 11 wired buttons, all of them inside a single group. Every walk here
  recurses (:func:`list_shapes`).
* **Shape names are not unique**, even within one sheet -- one sheet carried two
  shapes with the same name and different ``OnAction`` targets. Entries carry
  a container path and a 1-based index so a shape can be identified.
* **Pivot field collections are properties, not methods.** ``pt.RowFields``
  works; ``pt.RowFields()`` raises ``Member not found``. ``pt.PivotFields`` is
  the opposite -- it *must* be called. Both spellings are attempted.
* **A hidden ``PivotField.Position`` returns the error value -2146826246**
  rather than raising, and ``.Function`` / ``.CurrentPage`` raise on fields
  that are not data / page fields. Error-coded numbers are filtered by
  :func:`_number`.
* **``SlicerCache.PivotTables`` is a property too** (``sc.PivotTables()``
  raises "Invalid number of parameters"), and its items are user data --
  the distinct values of a data column -- so they are redacted (rule 10, F3).
"""

from __future__ import annotations

import logging
from typing import Any

log = logging.getLogger(__name__)

# --- enums ---------------------------------------------------------------
# Only the members this project can actually meet are named; anything else is
# reported as unknown(<n>) rather than guessed at.

MSO_SHAPE_TYPES = {
    1: "auto shape",
    2: "callout",
    3: "chart",
    4: "comment",
    5: "freeform",
    6: "group",
    7: "embedded OLE object",
    8: "form control",
    9: "line",
    10: "linked OLE object",
    11: "linked picture",
    12: "ActiveX control",
    13: "picture",
    14: "placeholder",
    15: "text effect",
    16: "media",
    17: "text box",
    19: "table",
    20: "canvas",
    21: "diagram",
    24: "SmartArt",
    25: "slicer",
    26: "web video",
    27: "content app",
    28: "graphic",
    29: "linked graphic",
    30: "3D model",
}

MSO_GROUP = 6
MSO_FORM_CONTROL = 8
MSO_ACTIVEX = 12
MSO_SLICER = 25
MSO_CHART = 3

# xlFormControl
XL_FORM_CONTROLS = {
    0: "button",
    1: "check box",
    2: "drop down",
    3: "edit box",
    4: "group box",
    5: "label",
    6: "list box",
    7: "option button",
    8: "scroll bar",
    9: "spinner",
}

# xlPivotFieldOrientation
XL_PIVOT_ORIENTATION = {0: "hidden", 1: "row", 2: "column", 3: "page", 4: "data"}

# xlConsolidationFunction
XL_CONSOLIDATION_FUNCTION = {
    -4157: "Sum",
    -4112: "Count",
    -4106: "Average",
    -4136: "Max",
    -4137: "Min",
    -4149: "Product",
    -4113: "CountNums",
    -4155: "StDev",
    -4156: "StDevP",
    -4164: "Var",
    -4165: "VarP",
    1000: "Unknown",
}

# xlChartType -- the members this workbook uses plus the common neighbours.
XL_CHART_TYPES = {
    1: "Area",
    4: "Line",
    5: "Pie",
    15: "3D Area",
    51: "Column Clustered",
    52: "Column Stacked",
    53: "Column Stacked 100",
    57: "Bar Clustered",
    58: "Bar Stacked",
    59: "Bar Stacked 100",
    62: "Doughnut",
    65: "Line Markers",
    69: "Pie Exploded",
    72: "XY Scatter",
    74: "XY Scatter Lines",
    75: "XY Scatter Lines No Markers",
    76: "XY Scatter Smooth",
    88: "Stock HLC",
    89: "Stock OHLC",
    90: "Stock VHLC",
    91: "Stock VOHLC",
    -4098: "3D Column",
    -4100: "3D Line",
    -4102: "3D Pie",
    -4111: "Combination",
    -4120: "Radar",
    -4151: "Surface",
}

# xlSlicerCacheType
XL_SLICER_CACHE_TYPES = {1: "pivot", 2: "table (OLAP/list)"}

# Excel hands back error values as very negative numbers instead of raising --
# a hidden PivotField's Position is -2146826246. Anything at or below this is
# an error code, not a number.
COM_ERROR_VALUE_FLOOR = -2_146_000_000

# Shape text can be a short caption or a paragraph of instructions.
# Captions identify buttons, so they are kept -- but bounded.
SHAPE_TEXT_LIMIT = 200

# A group nested this deep is a loop or a pathological drawing; stop rather
# than recurse forever.
MAX_GROUP_DEPTH = 12


# --- small guarded readers -----------------------------------------------


def _get(obj, attr, default=None):
    """``getattr`` that swallows COM failures. Half these members raise by design."""
    try:
        return getattr(obj, attr)
    except Exception:
        return default


def _text(obj, attr) -> str | None:
    value = _get(obj, attr)
    # An unresolvable COM member comes back as a bound method rather than
    # raising, and str() of one is "<bound method ListFillRange of ...>".
    # Every CDispatch is callable too, and none of them is text.
    if value is None or callable(value):
        return None
    try:
        text = str(value)
    except Exception:
        return None
    return text or None


def _number(obj, attr) -> float | int | None:
    """A numeric COM property, with Excel's in-band error values filtered out."""
    value = _get(obj, attr)
    if not isinstance(value, (int, float)) or isinstance(value, bool):
        return None
    if value <= COM_ERROR_VALUE_FLOOR:
        return None
    return int(value) if float(value).is_integer() else round(float(value), 2)


def _flag(obj, attr) -> bool | None:
    value = _get(obj, attr)
    if value is None or callable(value):
        return None
    return bool(value)


def _address(obj, attr) -> str | None:
    """Read a Range-valued property and return its address, releasing the Range.

    Holding a ``Range`` reference past the session pins ``EXCEL.EXE`` and forces
    a kill at teardown (CLAUDE.md discovered constraints), so the handle never
    escapes this function.
    """
    rng = _get(obj, attr)
    if rng is None:
        return None
    try:
        return str(rng.Address).replace("$", "")
    except Exception:
        return None
    finally:
        del rng


def _member(obj, attr: str, probe: str):
    """Resolve a COM member exposed either as a property or as a method.

    ``shape.TextFrame2`` is a property; ``shape.TextFrame.Characters`` is a
    method. **``callable()`` cannot tell them apart** -- every pywin32
    ``CDispatch`` defines ``__call__``, so a naive ``if callable(x): x()``
    invokes the default member of a perfectly good object and loses it. The
    only reliable test is whether the *next* member (``probe``) is reachable.
    """
    raw = _get(obj, attr)
    if raw is None:
        return None
    try:
        getattr(raw, probe)
        return raw
    except Exception:
        pass
    try:
        called = raw()
        getattr(called, probe)
        return called
    except Exception:
        return None


def _collection(obj, attr):
    """Return a COM collection whether it is exposed as a property or a method.

    ``pt.RowFields`` is a property and raises "Member not found" when called;
    ``pt.PivotFields`` is a method and returns a bound method when not called.
    Both spellings are tried, and the one that yields a countable collection
    wins.
    """
    for call in (False, True):
        try:
            candidate = getattr(obj, attr)
            if call:
                candidate = candidate()
            int(candidate.Count)  # proves it is a live collection
            return candidate
        except Exception:
            continue
    return None


def _count(obj, attr) -> int | None:
    coll = _collection(obj, attr)
    if coll is None:
        return None
    try:
        return int(coll.Count)
    except Exception:
        return None


def _iter(obj, attr):
    """Iterate a COM collection found under either spelling. Never raises."""
    coll = _collection(obj, attr)
    if coll is None:
        return
    try:
        for item in coll:
            yield item
    except Exception as exc:  # a collection that counts but will not iterate
        log.warning("collection %r stopped early: %s", attr, exc)


def _enum(value, table: dict, key: str = "") -> str | None:
    if value is None:
        return None
    try:
        number = int(value)
    except Exception:
        return None
    return table.get(number, f"unknown({number}){(' ' + key) if key else ''}")


# ------------------------------------------------------------------ shapes


def parse_on_action(on_action: str | None) -> dict[str, Any]:
    """Split ``'Book.xlsb'!Module.Procedure`` into its parts.

    Excel writes the OnAction of a shape as a workbook-qualified macro
    reference. The bare procedure name is what a rename has to find, so it is
    lifted out; ``on_action_module`` is present only when the author qualified
    the call.
    """
    if not on_action:
        return {}
    raw = on_action.strip()
    target = raw
    if "!" in raw:
        _, _, target = raw.rpartition("!")
    target = target.strip()

    module = None
    procedure = target
    if target.count(".") == 1:
        module, _, procedure = target.partition(".")

    parsed: dict[str, Any] = {"on_action": raw, "on_action_procedure": procedure or None}
    if module:
        parsed["on_action_module"] = module
    return parsed


def _shape_entry(shape, index: int, container: str, depth: int) -> dict[str, Any]:
    shape_type = _get(shape, "Type")
    entry: dict[str, Any] = {
        "name": _text(shape, "Name"),
        "index": index,
        "container": container or None,
        "depth": depth,
        "shape_type": _enum(shape_type, MSO_SHAPE_TYPES),
        "shape_type_id": int(shape_type) if isinstance(shape_type, (int, float)) else None,
    }

    entry.update(parse_on_action(_text(shape, "OnAction")))

    entry["top_left_cell"] = _address(shape, "TopLeftCell")
    entry["bottom_right_cell"] = _address(shape, "BottomRightCell")
    for attr, key in (("Left", "left"), ("Top", "top"), ("Width", "width"), ("Height", "height")):
        entry[key] = _number(shape, attr)
    entry["visible"] = _flag(shape, "Visible")

    alt_text = _text(shape, "AlternativeText")
    if alt_text:
        entry["alt_text"] = alt_text[:SHAPE_TEXT_LIMIT]

    text = _shape_text(shape)
    if text:
        entry["text"] = text

    if shape_type == MSO_FORM_CONTROL:
        entry["control"] = _form_control(shape)
    elif shape_type == MSO_ACTIVEX:
        entry["control"] = _activex_control(shape)
    elif shape_type == MSO_SLICER:
        entry["slicer"] = _text(shape, "Name")
    elif shape_type == MSO_CHART:
        entry["chart"] = _text(shape, "Name")

    return entry


def _shape_text(shape) -> str | None:
    """The shape's caption, via TextFrame2 then the legacy TextFrame."""
    for chain in (("TextFrame2", "TextRange", "Text"), ("TextFrame", "Characters", "Text")):
        node = shape
        for attr, probe in zip(chain, chain[1:]):
            node = _member(node, attr, probe)
            if node is None:
                break
        else:
            text = (_text(node, "Text") or "").strip()
            if text:
                return text[:SHAPE_TEXT_LIMIT]
    return None


def _form_control(shape) -> dict[str, Any]:
    """Form-control detail: kind, linked cell, list source, range for a scroll bar."""
    control: dict[str, Any] = {
        "kind": _enum(_get(shape, "FormControlType"), XL_FORM_CONTROLS),
        "family": "form control",
    }
    fmt = _get(shape, "ControlFormat")
    if fmt is None:
        return control
    for attr, key in (
        ("LinkedCell", "linked_cell"),
        ("ListFillRange", "list_fill_range"),
    ):
        value = _text(fmt, attr)
        if value:
            control[key] = value
    for attr, key in (
        ("Min", "min"),
        ("Max", "max"),
        ("SmallChange", "small_change"),
        ("LargeChange", "large_change"),
        ("DropDownLines", "drop_down_lines"),
    ):
        value = _number(fmt, attr)
        if value is not None:
            control[key] = value
    del fmt
    return control


def _activex_control(shape) -> dict[str, Any]:
    """ActiveX detail. The progID is exposed as a method under late binding."""
    control: dict[str, Any] = {"family": "ActiveX"}
    ole = _get(shape, "OLEFormat")
    if ole is None:
        return control

    for call in (True, False):
        try:
            prog_id = ole.progID() if call else ole.progID
            control["prog_id"] = str(prog_id)
            break
        except Exception:
            continue

    inner = _get(ole, "Object")
    if inner is not None:
        for attr, key in (
            ("Caption", "caption"),
            ("LinkedCell", "linked_cell"),
            ("ListFillRange", "list_fill_range"),
        ):
            value = _text(inner, attr)
            if value:
                control[key] = value[:SHAPE_TEXT_LIMIT]
        del inner
    del ole
    return control


def list_shapes(ws) -> list[dict[str, Any]]:
    """Every shape on a sheet, **including shapes nested inside groups**.

    ``ws.Shapes`` enumerates only the top level, which is how 11 wired buttons
    on one sheet stayed invisible to an audit. Each entry records the
    ``container`` path it was found under, so a grouped shape can be located.
    """
    found: list[dict[str, Any]] = []
    _walk_shapes(_get(ws, "Shapes"), found, container="", depth=0)
    return found


def _walk_shapes(shapes, found: list[dict[str, Any]], *, container: str, depth: int) -> None:
    if shapes is None:
        return
    if depth > MAX_GROUP_DEPTH:
        log.warning("shape nesting deeper than %d under %r; stopped", MAX_GROUP_DEPTH, container)
        return
    try:
        iterator = iter(shapes)
    except Exception as exc:
        log.warning("Shapes collection unreadable under %r: %s", container, exc)
        return

    index = 0
    while True:
        try:
            shape = next(iterator)
        except StopIteration:
            break
        except Exception as exc:
            log.warning("shape enumeration stopped under %r: %s", container, exc)
            break

        index += 1
        entry = _shape_entry(shape, index, container, depth)
        found.append(entry)

        if _get(shape, "Type") == MSO_GROUP:
            child_container = f"{container}{entry['name']}/" if entry["name"] else container
            _walk_shapes(
                _get(shape, "GroupItems"), found, container=child_container, depth=depth + 1
            )
        del shape


# ------------------------------------------------------------------ pivots


def _pivot_field(field, *, orientation_hint: str | None = None) -> dict[str, Any]:
    entry: dict[str, Any] = {
        "name": _text(field, "Name"),
        "source_name": _text(field, "SourceName"),
    }
    # SourceName comes back as an error value for the synthetic "Values" field.
    source = entry["source_name"]
    if source and source.lstrip("-").isdigit():
        entry["source_name"] = None

    orientation = orientation_hint or _enum(_get(field, "Orientation"), XL_PIVOT_ORIENTATION)
    if orientation:
        entry["orientation"] = orientation

    position = _number(field, "Position")
    if position is not None:
        entry["position"] = position

    function = _get(field, "Function")
    if isinstance(function, (int, float)) and not isinstance(function, bool):
        entry["function"] = _enum(function, XL_CONSOLIDATION_FUNCTION)

    number_format = _text(field, "NumberFormat")
    if number_format:
        entry["number_format"] = number_format

    # CurrentPage is documented as a String and is not one: it comes back as a
    # PivotItem CDispatch, whose Name is the selected caption. Read through it.
    current_page = _get(field, "CurrentPage")
    if current_page is not None:
        selection = _text(current_page, "Name") or (
            None if callable(current_page) else str(current_page)
        )
        if selection:
            entry["current_page"] = selection
        del current_page
    multiple = _flag(field, "EnableMultiplePageItems")
    if multiple is not None and orientation == "page":
        entry["allows_multiple_selection"] = multiple

    return entry


def list_pivot_tables(wb) -> list[dict[str, Any]]:
    """Every PivotTable, as a recipe: source, placed fields, aggregations.

    The *recipe* is captured -- where the data comes from, how it is grouped
    and what is aggregated -- never the cached records. ``cache_record_count``
    and ``refresh_date`` are captured but redacted before anything is
    committed: both describe the data, not the structure.
    """
    pivots: list[dict[str, Any]] = []
    for ws in wb.Worksheets:
        sheet_name = _text(ws, "Name")
        for pt in _iter(ws, "PivotTables"):
            entry: dict[str, Any] = {"sheet": sheet_name, "name": _text(pt, "Name")}

            entry["location"] = _address(pt, "TableRange1")
            entry["data_body_range"] = _address(pt, "DataBodyRange")
            entry["source_data"] = _text(pt, "SourceData")
            entry["refresh_date"] = _text(pt, "RefreshDate")

            cache = _member(pt, "PivotCache", "RecordCount")
            if cache is not None:
                entry["cache_index"] = _number(cache, "Index")
                entry["cache_source_data"] = _text(cache, "SourceData")
                entry["cache_record_count"] = _number(cache, "RecordCount")
                entry["cache_olap"] = _flag(cache, "OLAP")
                del cache

            for attr, key in (
                ("ManualUpdate", "manual_update"),
                ("RowGrand", "row_grand_totals"),
                ("ColumnGrand", "column_grand_totals"),
                ("EnableDrilldown", "enable_drilldown"),
                ("SaveData", "save_data"),
            ):
                entry[key] = _flag(pt, attr)

            for attr, key, orientation in (
                ("RowFields", "row_fields", "row"),
                ("ColumnFields", "column_fields", "column"),
                ("PageFields", "filter_fields", "page"),
                ("DataFields", "data_fields", "data"),
            ):
                entry[key] = [
                    _pivot_field(f, orientation_hint=orientation) for f in _iter(pt, attr)
                ]

            entry["calculated_fields"] = [
                {"name": _text(f, "Name"), "formula": _text(f, "Formula")}
                for f in _iter(pt, "CalculatedFields")
            ]
            entry["hidden_field_count"] = _count(pt, "HiddenFields")
            entry["total_field_count"] = _count(pt, "PivotFields")

            pivots.append(entry)
            del pt
        del ws
    return pivots


# ----------------------------------------------------------------- slicers


def list_slicer_caches(wb) -> list[dict[str, Any]]:
    """Slicer caches, the pivots each drives, and the slicers that show it.

    One cache can drive 30 pivots and surface as several slicers on different
    sheets -- that graph is the point. Item names are user data (the distinct
    values of the source column) and are redacted before commit; the tracked file keeps only
    ``filtered``.
    """
    caches: list[dict[str, Any]] = []
    for cache in _iter(wb, "SlicerCaches"):
        entry: dict[str, Any] = {
            "name": _text(cache, "Name"),
            "source_field": _text(cache, "SourceName"),
            "cache_type": _enum(_get(cache, "SlicerCacheType"), XL_SLICER_CACHE_TYPES),
            "require_manual_update": _flag(cache, "RequireManualUpdate"),
        }

        entry["pivot_tables"] = sorted(
            name for name in (_text(pt, "Name") for pt in _iter(cache, "PivotTables")) if name
        )
        entry["pivot_table_count"] = len(entry["pivot_tables"])

        items = [
            {"name": _text(item, "Name"), "selected": _flag(item, "Selected")}
            for item in _iter(cache, "SlicerItems")
        ]
        entry["items"] = items
        entry["item_count"] = len(items)
        selected = sum(1 for item in items if item["selected"])
        entry["selected_count"] = selected
        entry["filtered"] = bool(items) and selected != len(items)

        entry["slicers"] = [
            {
                "name": _text(sl, "Name"),
                "caption": _text(sl, "Caption"),
                "sheet": _text(_get(sl, "Parent"), "Name"),
                "shape": _text(_get(sl, "Shape"), "Name"),
                "columns": _number(sl, "NumberOfColumns"),
                "top": _number(sl, "Top"),
                "left": _number(sl, "Left"),
                "width": _number(sl, "Width"),
                "height": _number(sl, "Height"),
            }
            for sl in _iter(cache, "Slicers")
        ]

        caches.append(entry)
        del cache
    return caches


# ------------------------------------------------------------------ charts


def _series_entries(chart) -> list[dict[str, Any]]:
    series: list[dict[str, Any]] = []
    for index, sr in enumerate(_iter(chart, "SeriesCollection"), 1):
        series.append(
            {
                "index": index,
                "name": _text(sr, "Name"),
                "formula": _text(sr, "Formula"),
                "chart_type": _enum(_get(sr, "ChartType"), XL_CHART_TYPES),
                "axis_group": _number(sr, "AxisGroup"),
                "plot_order": _number(sr, "PlotOrder"),
            }
        )
        del sr
    return series


def _chart_entry(chart, *, sheet: str | None, name: str | None, kind: str) -> dict[str, Any]:
    entry: dict[str, Any] = {
        "name": name,
        "sheet": sheet,
        "kind": kind,
        "chart_type": _enum(_get(chart, "ChartType"), XL_CHART_TYPES),
        "has_title": _flag(chart, "HasTitle"),
        "has_legend": _flag(chart, "HasLegend"),
    }
    title = _get(chart, "ChartTitle")
    if title is not None:
        entry["title"] = _text(title, "Text")
        del title
    entry["series"] = _series_entries(chart)
    entry["series_count"] = len(entry["series"])
    return entry


def list_charts(wb) -> list[dict[str, Any]]:
    """Embedded chart objects and chart sheets, with every series formula.

    The series ``=SERIES(...)`` formula is the binding: it can name the
    ``OFFSET``-driven workbook names (``tOpen``, ``Time_start_D_Range``) that
    make the plots follow the scroll bars. That text is structure and is kept in
    full; the chart *title* is not -- a linked title carries a data value.
    """
    charts: list[dict[str, Any]] = []

    for ws in wb.Worksheets:
        sheet_name = _text(ws, "Name")
        for co in _iter(ws, "ChartObjects"):
            chart = _get(co, "Chart")
            if chart is None:
                continue
            entry = _chart_entry(chart, sheet=sheet_name, name=_text(co, "Name"), kind="embedded")
            entry["top_left_cell"] = _address(co, "TopLeftCell")
            for attr, key in (
                ("Left", "left"),
                ("Top", "top"),
                ("Width", "width"),
                ("Height", "height"),
            ):
                entry[key] = _number(co, attr)
            charts.append(entry)
            del chart, co
        del ws

    for chart_sheet in _iter(wb, "Charts"):
        charts.append(
            _chart_entry(
                chart_sheet, sheet=None, name=_text(chart_sheet, "Name"), kind="chart sheet"
            )
        )
        del chart_sheet

    return charts


# ---------------------------------------------------------------- assembly


def inspect_objects(wb) -> dict[str, Any]:
    """Shapes (per sheet), pivots, slicer caches and charts for one workbook."""
    shapes_by_sheet: dict[str, list[dict[str, Any]]] = {}
    for ws in wb.Worksheets:
        name = _text(ws, "Name")
        if name is None:
            continue
        shapes_by_sheet[name] = list_shapes(ws)
        del ws

    return {
        "shapes_by_sheet": shapes_by_sheet,
        "pivot_tables": list_pivot_tables(wb),
        "slicer_caches": list_slicer_caches(wb),
        "charts": list_charts(wb),
    }


def summarise_objects(objects: dict[str, Any]) -> dict[str, Any]:
    """Counts for the report summary, plus the OnAction procedure index.

    ``on_action_procedures`` is the list a rename has to satisfy: every VBA
    procedure reachable from a button. It is what unblocks the deferred
    identifier renames in TODO.md.
    """
    shapes = [s for sheet in objects.get("shapes_by_sheet", {}).values() for s in sheet]
    wired = [s for s in shapes if s.get("on_action")]
    procedures = sorted({s["on_action_procedure"] for s in wired if s.get("on_action_procedure")})

    pivots = objects.get("pivot_tables", [])
    caches = objects.get("slicer_caches", [])
    charts = objects.get("charts", [])

    return {
        "shapes": len(shapes),
        "shapes_top_level": sum(1 for s in shapes if s.get("depth") == 0),
        "shapes_grouped": sum(1 for s in shapes if (s.get("depth") or 0) > 0),
        "shapes_with_on_action": len(wired),
        "shapes_form_controls": sum(1 for s in shapes if s.get("shape_type") == "form control"),
        "shapes_activex": sum(1 for s in shapes if s.get("shape_type") == "ActiveX control"),
        "on_action_procedures": procedures,
        "pivot_tables": len(pivots),
        "pivot_calculated_fields": sum(len(p.get("calculated_fields", [])) for p in pivots),
        "slicer_caches": len(caches),
        "slicers": sum(len(c.get("slicers", [])) for c in caches),
        "charts": len(charts),
        "chart_series": sum(c.get("series_count") or 0 for c in charts),
    }


# --------------------------------------------------------------- redaction

REDACTED = "<redacted>"


def redact_objects(clean: dict[str, Any]) -> None:
    """Strip object-level business data from an already-copied report, in place.

    Called by :func:`tools.inspect_workbook.redact_values`, which owns the
    deepcopy. What goes and why:

    * **slicer items** -- they are the distinct values of a data column:
      the distinct values of a data column. Only ``filtered`` survives, per the
      frontend guide's "filtered/unfiltered" rule.
    * **pivot ``current_page``** -- the current filter selection is a value.
    * **``cache_record_count`` / ``refresh_date``** -- how many trades there are
      and when they were last refreshed. Both describe the data, and both churn
      the tracked diff on every user refresh.
    * **chart titles** -- often linked to cells, so a title can carry the last
      value a linked title last displayed.

    Shape captions, field names, formulas and series formulas stay: they are
    structure, in the same class as sheet names and table column names, and
    they are the whole point of the inventory.
    """
    for cache in clean.get("slicer_caches", []):
        if "items" in cache:
            cache["items"] = REDACTED
        if "item_count" in cache:
            cache["item_count"] = REDACTED
        if "selected_count" in cache:
            cache["selected_count"] = REDACTED

    for pivot in clean.get("pivot_tables", []):
        for key in ("refresh_date", "cache_record_count"):
            if pivot.get(key) is not None:
                pivot[key] = REDACTED
        for key in ("row_fields", "column_fields", "filter_fields", "data_fields"):
            for field in pivot.get(key, []):
                if "current_page" in field:
                    field["current_page"] = REDACTED

    for chart in clean.get("charts", []):
        if chart.get("title") is not None:
            chart["title"] = REDACTED
