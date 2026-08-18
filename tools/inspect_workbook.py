"""Read-only inspection of the Excel frontend: sheets, cells, names, tables.

Every function here takes an already-open workbook (or worksheet) handle from
:class:`tools.excel_session.ExcelSession` and only reads. Nothing in this module
writes, saves, or recalculates.

Hard-won COM rules this module follows (see CLAUDE.md "Discovered constraints"):

* ``Range.Address`` is a **property**, not a method, under pywin32 late binding.
  Calling ``cell.Address(False, False)`` raises ``TypeError``. Use ``.Address``
  and post-process the ``$`` signs.
* **Per-cell COM access is ~175x slower than a bulk array read** (400 cells:
  1.4s per-cell vs 0.008s bulk). Always read ``.Value`` / ``.Formula`` as a
  block; never loop cell by cell over a large range.
* ``Range.NumberFormat`` returns ``None`` when the range has mixed formats, so
  it cannot be bulk-read. Number formats are collected per cell, which is why
  :func:`read_range` is capped by ``max_cells``.
* ``SpecialCells`` raises ``com_error`` on a **protected sheet**, and also when
  nothing matches. Both are caught.
* ``ListObjects`` (Excel Tables) may not exist on legacy ``.xls`` workbooks;
  access is guarded.

Frontend guide Phase 1 added the *objects* half -- shapes with their OnAction
wiring, pivot recipes, slicer caches and chart series -- which lives in
:mod:`tools.inspect_objects` and is folded into the report here.
"""

from __future__ import annotations

import datetime as _dt
import json
import logging
from decimal import Decimal
from pathlib import Path
from typing import Any

from tools.inspect_objects import inspect_objects, redact_objects, summarise_objects

log = logging.getLogger(__name__)

# Bumped when the structure report gains or changes a section, so a diff of two
# metadata files can be read with the right expectations.
#   1 -- worksheets, named ranges, tables, formula samples
#   2 -- + per-sheet ``shapes``, ``pivot_tables``, ``slicer_caches``, ``charts``
SCHEMA_VERSION = 2

# xlSheetVisible / xlSheetHidden / xlSheetVeryHidden
VISIBILITY = {-1: "visible", 0: "hidden", 2: "very hidden"}

# xlCellTypeFormulas
XL_CELL_TYPE_FORMULAS = -4123

# read_range refuses to materialise more than this many cells unless told to.
# Guards against a sheet whose UsedRange is 100k rows deep.
DEFAULT_MAX_CELLS = 5_000

# How many formula examples to sample per sheet in the structure report.
FORMULA_SAMPLE_LIMIT = 25


def _clean_address(address: str) -> str:
    """'$B$12' -> 'B12'. Sheet-qualified addresses are left intact."""
    return address.replace("$", "") if address else address


def to_jsonable(value: Any) -> Any:
    """Coerce a COM cell value into something ``json.dump`` accepts.

    pywin32 hands back ``pywintypes.datetime`` for dates and ``Decimal`` for
    currency-formatted cells; neither is JSON-serialisable.
    """
    if value is None or isinstance(value, (bool, int, float, str)):
        return value
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, (_dt.datetime, _dt.date, _dt.time)):
        return value.isoformat()
    return str(value)


def _sheet_protection(ws) -> dict[str, bool]:
    out = {}
    for attr, key in (
        ("ProtectContents", "contents"),
        ("ProtectDrawingObjects", "drawing_objects"),
        ("ProtectScenarios", "scenarios"),
    ):
        try:
            out[key] = bool(getattr(ws, attr))
        except Exception:
            out[key] = False
    return out


# ---------------------------------------------------------------- worksheets


def list_worksheets(wb) -> list[dict[str, Any]]:
    """Every worksheet, including hidden and very hidden ones.

    Returns name, index, visibility, used range address and dimensions,
    protection state, and counts of shapes and tables.
    """
    sheets: list[dict[str, Any]] = []
    for ws in wb.Worksheets:
        entry: dict[str, Any] = {
            "name": ws.Name,
            "index": int(ws.Index),
            "visibility": VISIBILITY.get(int(ws.Visible), f"unknown({ws.Visible})"),
            "protection": _sheet_protection(ws),
        }

        try:
            used = ws.UsedRange
            entry["used_range"] = _clean_address(used.Address)
            entry["rows"] = int(used.Rows.Count)
            entry["columns"] = int(used.Columns.Count)
            entry["cells"] = entry["rows"] * entry["columns"]
            entry["first_row"] = int(used.Row)
            entry["first_column"] = int(used.Column)
        except Exception as exc:
            entry["used_range"] = None
            entry["read_error"] = f"UsedRange unreadable: {exc}"

        # Tables: guarded -- legacy .xls may have no ListObjects at all.
        try:
            entry["table_count"] = int(ws.ListObjects.Count)
        except Exception:
            entry["table_count"] = None
            entry.setdefault("notes", []).append("ListObjects unavailable (legacy format?)")

        try:
            entry["shape_count"] = int(ws.Shapes.Count)
        except Exception:
            entry["shape_count"] = None

        sheets.append(entry)
    return sheets


# --------------------------------------------------------------------- cells


def read_range(ws, address: str, *, max_cells: int = DEFAULT_MAX_CELLS) -> dict[str, Any]:
    """Read a range cell by cell: address, value, formula, number format.

    Distinguishes the three things spec §8 asks for:

    * ``formula``       -- the formula text, or None if the cell is a literal
    * ``value``         -- the literal value, or the *formula result*
    * ``has_formula``   -- which of the two the cell actually is

    ``.Value`` and ``.Formula`` are fetched as bulk arrays (fast); number
    formats have to be read per cell, hence ``max_cells``.
    """
    rng = ws.Range(address)
    total = int(rng.Rows.Count) * int(rng.Columns.Count)
    truncated = total > max_cells
    if truncated:
        # Trim to whole rows so the block stays rectangular and meaningful.
        cols = max(int(rng.Columns.Count), 1)
        keep_rows = max(max_cells // cols, 1)
        rng = rng.Resize(keep_rows, cols)
        log.warning(
            "%s!%s has %d cells; truncated to %d",
            ws.Name, address, total, keep_rows * cols,
        )

    n_rows, n_cols = int(rng.Rows.Count), int(rng.Columns.Count)
    first_row, first_col = int(rng.Row), int(rng.Column)

    values = _as_grid(rng.Value, n_rows, n_cols)
    formulas = _as_grid(rng.Formula, n_rows, n_cols)

    # A single NumberFormat for the whole block means it is uniform; None means
    # mixed, and we must ask each cell individually.
    uniform_format = None
    try:
        nf = rng.NumberFormat
        if isinstance(nf, str):
            uniform_format = nf
    except Exception:
        pass

    cells: list[dict[str, Any]] = []
    for r in range(n_rows):
        for c in range(n_cols):
            value = values[r][c]
            formula = formulas[r][c]
            is_formula = isinstance(formula, str) and formula.startswith("=")
            if value is None and not is_formula:
                continue  # skip empty cells -- keeps the report readable

            cell = rng.Cells(r + 1, c + 1)
            entry = {
                "address": _clean_address(cell.Address),
                "row": first_row + r,
                "column": first_col + c,
                "value": to_jsonable(value),
                "formula": formula if is_formula else None,
                "has_formula": is_formula,
            }
            if uniform_format is not None:
                entry["number_format"] = uniform_format
            else:
                try:
                    entry["number_format"] = cell.NumberFormat
                except Exception:
                    entry["number_format"] = None
            cells.append(entry)

    return {
        "sheet": ws.Name,
        "requested_range": address,
        "read_range": _clean_address(rng.Address),
        "total_cells": total,
        "truncated": truncated,
        "non_empty_cells": len(cells),
        "cells": cells,
    }


def _as_grid(raw: Any, n_rows: int, n_cols: int) -> list[list[Any]]:
    """Normalise ``.Value`` / ``.Formula`` into a 2D list.

    COM returns a scalar for a 1x1 range and a tuple of tuples otherwise.
    """
    if n_rows == 1 and n_cols == 1:
        return [[raw]]
    return [list(row) for row in raw]


def sample_formulas(ws, limit: int = FORMULA_SAMPLE_LIMIT) -> dict[str, Any]:
    """Count formula cells on a sheet and return a few examples.

    ``SpecialCells`` raises on a protected sheet and when nothing matches;
    both are reported rather than raised.
    """
    try:
        found = ws.Cells.SpecialCells(XL_CELL_TYPE_FORMULAS)
    except Exception as exc:
        reason = "sheet is protected" if _sheet_protection(ws)["contents"] else "no formula cells"
        return {"count": None, "samples": [], "unavailable": f"{reason} ({type(exc).__name__})"}

    try:
        count = int(found.Count)
    except Exception:
        count = None

    samples: list[dict[str, Any]] = []
    try:
        for area in found.Areas:
            for cell in area:
                samples.append(
                    {
                        "address": _clean_address(cell.Address),
                        "formula": cell.Formula,
                        "value": to_jsonable(cell.Value),
                    }
                )
                if len(samples) >= limit:
                    break
            if len(samples) >= limit:
                break
    except Exception as exc:
        log.warning("formula sampling on %r stopped early: %s", ws.Name, exc)

    return {"count": count, "samples": samples, "sample_limit": limit}


# --------------------------------------------------------------- named ranges


def list_named_ranges(wb) -> list[dict[str, Any]]:
    """Workbook- and sheet-scoped names, with refers-to and resolvability.

    This workbook-class file is full of Excel's own internal names
    (``_xlfn.*`` function shims, ``_FilterDatabase``); they are flagged as
    ``builtin`` so a caller can ignore them without losing them.
    """
    names: list[dict[str, Any]] = []
    wb_name = wb.Name
    for nm in wb.Names:
        entry: dict[str, Any] = {"name": None, "scope": None, "refers_to": None}
        try:
            entry["name"] = nm.Name
        except Exception as exc:
            entry["read_error"] = f"name unreadable: {exc}"
            names.append(entry)
            continue

        try:
            parent = nm.Parent.Name
            entry["scope"] = "workbook" if parent == wb_name else "worksheet"
            entry["scope_name"] = parent
        except Exception:
            entry["scope"] = "unknown"

        try:
            entry["refers_to"] = nm.RefersTo
        except Exception as exc:
            entry["refers_to"] = None
            entry["read_error"] = f"RefersTo unreadable: {exc}"

        try:
            entry["visible"] = bool(nm.Visible)
        except Exception:
            entry["visible"] = None

        # A name pointing at a real range resolves; one holding a constant,
        # a formula, or a broken reference does not.
        try:
            entry["resolved_range"] = _clean_address(nm.RefersToRange.Address)
            entry["resolves_to_range"] = True
        except Exception:
            entry["resolved_range"] = None
            entry["resolves_to_range"] = False

        short = str(entry["name"] or "")
        refers = str(entry["refers_to"] or "")
        entry["builtin"] = short.startswith("_xlfn.") or "_FilterDatabase" in short
        entry["broken"] = "#REF" in refers or "#NAME?" in refers

        names.append(entry)
    return names


# ---------------------------------------------------------------------tables


def list_tables(wb) -> list[dict[str, Any]]:
    """Excel Tables (ListObjects) across every worksheet.

    Guarded throughout: legacy ``.xls`` workbooks predate ListObjects, so the
    collection may be missing rather than empty.
    """
    tables: list[dict[str, Any]] = []
    for ws in wb.Worksheets:
        try:
            list_objects = ws.ListObjects
            count = int(list_objects.Count)
        except Exception as exc:
            log.debug("no ListObjects on %r: %s", ws.Name, exc)
            continue
        if not count:
            continue

        for lo in list_objects:
            entry: dict[str, Any] = {"sheet": ws.Name}
            try:
                entry["name"] = lo.Name
            except Exception as exc:
                entry["name"] = None
                entry["read_error"] = str(exc)

            for attr, key, cast in (
                ("Range", "range", lambda v: _clean_address(v.Address)),
                ("HeaderRowRange", "header_range", lambda v: _clean_address(v.Address)),
                ("DataBodyRange", "data_range", lambda v: _clean_address(v.Address)),
                ("ShowTotals", "show_totals", bool),
                ("ShowAutoFilter", "show_autofilter", bool),
            ):
                try:
                    entry[key] = cast(getattr(lo, attr))
                except Exception:
                    entry[key] = None

            try:
                entry["row_count"] = int(lo.ListRows.Count)
            except Exception:
                entry["row_count"] = None

            try:
                entry["columns"] = [col.Name for col in lo.ListColumns]
                entry["column_count"] = len(entry["columns"])
            except Exception as exc:
                entry["columns"] = []
                entry["column_count"] = None
                entry.setdefault("notes", []).append(f"columns unreadable: {exc}")

            try:
                entry["has_filter"] = bool(lo.AutoFilter.FilterMode) if lo.AutoFilter else False
            except Exception:
                entry["has_filter"] = None

            tables.append(entry)
    return tables


# ----------------------------------------------------------------- redaction

REDACTED = "<redacted>"


def redact_values(report: dict[str, Any]) -> dict[str, Any]:
    """Strip cell values and formula results, keeping the structure.

    ``metadata/`` is tracked in Git, and a real workbook's values are the
    user's business data -- account numbers, prices, P&L. Structure (sheets,
    names, tables, formula *text*) is what makes a useful diff; the results do
    not. Anything committed must go through this.

    Returns a new dict; the input is not modified.
    """
    import copy

    clean = copy.deepcopy(report)

    for info in clean.get("formulas", {}).values():
        for sample in info.get("samples", []):
            if "value" in sample:
                sample["value"] = REDACTED

    # Frontend objects carry their own business data -- slicer items are the
    # distinct values of a data column, a pivot's record count is how many
    # records there are, a linked chart title is a data value.
    redact_objects(clean)

    # A range read is nothing but values -- drop it rather than gut it.
    if "range_read" in clean:
        original = clean.pop("range_read")
        clean["range_read_omitted"] = {
            "sheet": original.get("sheet"),
            "requested_range": original.get("requested_range"),
            "non_empty_cells": original.get("non_empty_cells"),
            "reason": "values redacted (--no-values)",
        }

    clean["redacted"] = True
    return clean


PROJECT_ROOT = Path(__file__).resolve().parents[1]
METADATA_DIR = PROJECT_ROOT / "metadata"
METADATA_LOCAL_DIR = METADATA_DIR / "local"


def write_metadata(
    report: dict[str, Any],
    stem: str,
    *,
    with_values: bool = False,
    metadata_dir: Path | None = None,
) -> tuple[Path, Path | None]:
    """Write the structure report, redacted by default.

    The tracked file ``metadata/<stem>-structure.json`` **can only ever contain
    redacted structure** — it is written through :func:`redact_values` on every
    path, with no flag to turn that off. Cell values are business data and
    ``metadata/`` is version-controlled.

    ``with_values`` is purely additive: it writes a second, full-value copy to
    ``metadata/local/<stem>-structure.local.json``, which is gitignored.

    Returns ``(tracked_path, local_path_or_None)``.
    """
    base = metadata_dir or METADATA_DIR
    base.mkdir(parents=True, exist_ok=True)

    tracked = base / f"{stem}-structure.json"
    tracked.write_text(
        json.dumps(redact_values(report), indent=2, ensure_ascii=False), encoding="utf-8"
    )

    local_path: Path | None = None
    if with_values:
        local_dir = base / "local"
        local_dir.mkdir(parents=True, exist_ok=True)
        local_path = local_dir / f"{stem}-structure.local.json"
        local_path.write_text(
            json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8"
        )

    return tracked, local_path


# ------------------------------------------------------------------ assembly


def inspect_workbook(
    wb, *, formula_samples: bool = True, objects: bool = True
) -> dict[str, Any]:
    """Full read-only structure report for an open workbook.

    ``objects=False`` skips the frontend-object pass (shapes, pivots, slicers,
    charts) and produces a schema-1-shaped report -- useful only for comparing
    against metadata written before the frontend guide.
    """
    report: dict[str, Any] = {
        "schema_version": SCHEMA_VERSION if objects else 1,
        "workbook": {
            "name": wb.Name,
            "path": wb.FullName,
            "read_only": bool(wb.ReadOnly),
        },
    }

    for attr, key in (("FileFormat", "file_format"), ("HasVBProject", "has_vb_project")):
        try:
            value = getattr(wb, attr)
            report["workbook"][key] = bool(value) if key == "has_vb_project" else int(value)
        except Exception:
            report["workbook"][key] = None

    report["worksheets"] = list_worksheets(wb)
    report["named_ranges"] = list_named_ranges(wb)
    report["tables"] = list_tables(wb)

    if formula_samples:
        by_sheet = {}
        for ws in wb.Worksheets:
            by_sheet[ws.Name] = sample_formulas(ws)
        report["formulas"] = by_sheet

    object_summary: dict[str, Any] = {}
    if objects:
        found = inspect_objects(wb)
        object_summary = summarise_objects(found)

        # Shapes belong to their sheet (frontend guide step 1.1); the rest are
        # workbook-wide and sit alongside `tables`.
        shapes_by_sheet = found["shapes_by_sheet"]
        for sheet in report["worksheets"]:
            shapes = shapes_by_sheet.get(sheet["name"], [])
            sheet["shapes"] = shapes
            # `shape_count` stays what it always was -- Excel's own top-level
            # count -- so a schema-1 diff does not move. The recursive total is
            # a new key beside it.
            sheet["shape_count_total"] = len(shapes)

        report["pivot_tables"] = found["pivot_tables"]
        report["slicer_caches"] = found["slicer_caches"]
        report["charts"] = found["charts"]

    names = report["named_ranges"]
    report["summary"] = {
        "worksheets": len(report["worksheets"]),
        "worksheets_hidden": sum(
            1 for s in report["worksheets"] if s["visibility"] == "hidden"
        ),
        "worksheets_very_hidden": sum(
            1 for s in report["worksheets"] if s["visibility"] == "very hidden"
        ),
        "worksheets_protected": sum(
            1 for s in report["worksheets"] if s.get("protection", {}).get("contents")
        ),
        "named_ranges": len(names),
        "named_ranges_user": sum(1 for n in names if not n.get("builtin")),
        "named_ranges_builtin": sum(1 for n in names if n.get("builtin")),
        "named_ranges_broken": sum(1 for n in names if n.get("broken")),
        "tables": len(report["tables"]),
    }
    report["summary"].update(object_summary)
    return report
