"""Frontend read and write primitives: cells, formulas, names, tables.

Frontend guide Phase 2. These are **primitives only** -- they do the smallest
correct thing and report exactly what they did. None of them is a workflow: the
propose -> approve -> apply -> verify ceremony (F1) lives above this layer, and
until it exists these may only be pointed at a scratch copy.

    from tools.frontend_ops import read_cells, write_formula

    with ExcelSession() as session:
        wb = session.open_workbook(scratch, mode=WRITE, backups_dir=tmp)
        ws = wb.Worksheets("Sheet1")
        write_formula(ws, "BZ500", "=SEQUENCE(3)")   # spills, because F5
        session.save_workbook(wb)

What the rules force on this module:

* **F8 -- protected sheets stop, not bypass.** Every writer checks
  ``ProtectContents`` *before* it writes and raises :class:`SheetProtectedError`.
  This is deliberately proactive: Excel does raise on its own, but a caught
  ``com_error`` is indistinguishable from a dozen other failures, and F8 is
  about refusing rather than trying.
* **F5 -- formulas are written as formulas**, and as the *right kind* of
  formula. On this Excel, ``Range.Formula = "=SEQUENCE(3)"`` stores
  ``=@SEQUENCE(3)``: the implicit-intersection operator is inserted silently,
  ``HasSpill`` comes back False, and the formula returns one value instead of
  three. So ``write_formula`` writes ``.Formula2`` by default, and a cell that
  currently holds a legacy CSE array is refused rather than silently converted
  to a spill (:class:`SpillModeError`).
* **F6 -- calc-mode honesty.** Every write returns the ``calculation_mode`` in
  force when it ran, so a caller cannot quietly assume the result is fresh. A
  targeted ``Range.Calculate()`` is available via ``calculate=True`` and is
  mandatory when the caller needs the *result* in the same operation.
* **F3 -- values are data, structure is code.** There is deliberately **no
  ``write_value`` primitive here.** Writing data into cells needs a change-set
  that marks itself a data-write and a user who approves it as one; that is a
  Phase 3 concern, and adding the primitive early would make it easy to skip.
* The ``$AP$``/``$AQ$`` lesson is a tool rule: :func:`resize_table` refuses a
  new range that drops the header row or loses columns unless the caller says
  so explicitly. The ``AQ110000`` lesson is the same: :func:`clear_range`
  refuses whole columns and huge blocks unless explicitly flagged.
"""

from __future__ import annotations

import logging
import re
from typing import Any

from tools.inspect_workbook import to_jsonable

log = logging.getLogger(__name__)

# read_cells reports per-cell array/spill state, which cannot be bulk-read, so
# it is a *precise* reader rather than a bulk scanner. inspect_workbook's
# read_range remains the one for sweeping a whole UsedRange.
DEFAULT_MAX_CELLS = 2_000

# clear_range refuses anything bigger than this without an explicit flag. The
# AQ110000 incident cleared to the bottom of the sheet; a legitimate targeted
# clear never needs this many rows.
MAX_CLEAR_ROWS = 50_000

# xlCalculation
CALCULATION_MODES = {-4105: "automatic", -4135: "manual", 2: "semiautomatic"}

# A whole-column ("A:A", "$A:$C") or whole-row ("1:1", "$3:$7") address: no
# cell letters and digits together on both sides.
WHOLE_COLUMN = re.compile(r"^\$?[A-Za-z]{1,3}(:\$?[A-Za-z]{1,3})?$")
WHOLE_ROW = re.compile(r"^\$?\d+(:\$?\d+)?$")


class FrontendOpsError(RuntimeError):
    """Base class for a refused or failed frontend operation."""


class SheetProtectedError(FrontendOpsError):
    """The target sheet is protected. F8: report and stop, never unprotect."""


class SpillModeError(FrontendOpsError):
    """The write would silently convert between a CSE array and a spill."""


class TableResizeError(FrontendOpsError):
    """A table resize would drop the header row or lose columns."""


class UnboundedClearError(FrontendOpsError):
    """A clear was aimed at a whole column/row or an implausibly large block."""


class NamedRangeError(FrontendOpsError):
    """A workbook name could not be created, read or deleted."""


# ------------------------------------------------------------------ helpers


def _clean(address: str | None) -> str | None:
    """'$B$12' -> 'B12'. Same normalisation as inspect_workbook._clean_address."""
    return address.replace("$", "") if address else address


def _try(obj, attr, default=None):
    try:
        return getattr(obj, attr)
    except Exception:
        return default


def _try_address(obj, attr) -> str | None:
    """Read a Range-valued property as an address, releasing the Range.

    A live ``Range`` reference pins ``EXCEL.EXE`` past teardown, so it never
    leaves this function (CLAUDE.md discovered constraints).
    """
    rng = _try(obj, attr)
    if rng is None:
        return None
    try:
        return _clean(str(rng.Address))
    except Exception:
        return None
    finally:
        del rng


def calculation_mode(app) -> str:
    """The Application's calculation mode, named. F6 depends on saying this out loud."""
    raw = _try(app, "Calculation")
    try:
        return CALCULATION_MODES.get(int(raw), f"unknown({raw})")
    except Exception:
        return "unreadable"


def _require_unprotected(ws) -> None:
    """F8: a protected sheet stops the operation. Unprotecting is the user's act."""
    if bool(_try(ws, "ProtectContents", False)):
        raise SheetProtectedError(
            f"sheet {ws.Name!r} is protected (ProtectContents=True); refusing to write. "
            "Unprotecting a sheet is a manual user action, never the tool's (F8)."
        )


def _array_state(cell) -> dict[str, Any]:
    """How this cell participates in an array, if at all.

    Four states, and they are not interchangeable:

    * ``spill anchor``  -- a dynamic-array formula lives here and spills
    * ``spilled``       -- a neighbour's spill landed here; it holds no formula
    * ``CSE array``     -- a legacy Ctrl+Shift+Enter array
    * ``None``          -- an ordinary cell
    """
    state: dict[str, Any] = {"array_kind": None, "spill_range": None, "array_range": None}

    if bool(_try(cell, "HasSpill", False)):
        spill_to = _try_address(cell, "SpillingToRange")
        parent = _try_address(cell, "SpillParent")
        own = _clean(str(_try(cell, "Address", "")))
        if parent and parent != own:
            state["array_kind"] = "spilled"
            state["spill_parent"] = parent
        else:
            state["array_kind"] = "spill anchor"
        state["spill_range"] = spill_to
    elif bool(_try(cell, "HasArray", False)):
        state["array_kind"] = "CSE array"
        state["array_range"] = _try_address(cell, "CurrentArray")

    return state


def _as_grid(raw: Any, n_rows: int, n_cols: int) -> list[list[Any]]:
    """COM returns a scalar for a 1x1 range and a tuple of tuples otherwise."""
    if n_rows == 1 and n_cols == 1:
        return [[raw]]
    return [list(row) for row in raw]


# ------------------------------------------------------------------ readers


def read_cells(
    ws, address: str, *, max_cells: int = DEFAULT_MAX_CELLS, include_empty: bool = False
) -> dict[str, Any]:
    """Read a range precisely: value, .Formula, .Formula2, number format, spill state.

    ``.Formula`` and ``.Formula2`` are both reported because they **disagree**,
    and the disagreement is the useful part: a cell holding a dynamic-array
    formula reads ``=SEQUENCE(3)`` from one and ``=@SEQUENCE(3)`` from the other
    when it was written the legacy way. Round-tripping a formula means
    round-tripping ``.Formula2``.

    Empty cells are skipped by default -- there is nothing to round-trip in one.
    ``include_empty=True`` keeps them, which a change-set snapshot needs: a cell
    that a clear emptied has to *appear* in the after-state as empty, or the
    clear looks like it never happened.
    """
    rng = ws.Range(address)
    total = int(rng.Rows.Count) * int(rng.Columns.Count)
    truncated = total > max_cells
    if truncated:
        cols = max(int(rng.Columns.Count), 1)
        rng = rng.Resize(max(max_cells // cols, 1), cols)
        log.warning("%s!%s has %d cells; truncated to %s", ws.Name, address, total, rng.Address)

    n_rows, n_cols = int(rng.Rows.Count), int(rng.Columns.Count)
    first_row, first_col = int(rng.Row), int(rng.Column)

    values = _as_grid(rng.Value, n_rows, n_cols)
    formulas = _as_grid(rng.Formula, n_rows, n_cols)
    try:
        formula2s = _as_grid(rng.Formula2, n_rows, n_cols)
    except Exception:
        # Formula2 predates nothing we support, but an older Excel may lack it.
        formula2s = [[None] * n_cols for _ in range(n_rows)]

    cells: list[dict[str, Any]] = []
    for r in range(n_rows):
        for c in range(n_cols):
            value, formula, formula2 = values[r][c], formulas[r][c], formula2s[r][c]
            is_formula = isinstance(formula, str) and formula.startswith("=")
            if value is None and not is_formula and not include_empty:
                continue  # an empty cell has nothing to round-trip

            cell = rng.Cells(r + 1, c + 1)
            entry: dict[str, Any] = {
                "address": _clean(str(cell.Address)),
                "row": first_row + r,
                "column": first_col + c,
                "value": to_jsonable(value),
                "formula": formula if is_formula else None,
                "formula2": formula2 if isinstance(formula2, str) and formula2.startswith("=") else None,
                "has_formula": is_formula,
                "number_format": _try(cell, "NumberFormat"),
            }
            entry.update(_array_state(cell))
            cells.append(entry)
            del cell

    result = {
        "sheet": ws.Name,
        "requested_range": address,
        "read_range": _clean(str(rng.Address)),
        "total_cells": total,
        "truncated": truncated,
        # `non_empty_cells` counts what it says even when the empties were
        # kept: with include_empty=True the two differ, and a field named
        # non_empty_cells that counts blanks is a trap for the next caller.
        "non_empty_cells": sum(
            1 for c in cells if c["has_formula"] or c["value"] is not None
        ),
        "returned_cells": len(cells),
        "cells": cells,
    }
    del rng
    return result


def read_name(wb, name: str) -> dict[str, Any]:
    """One workbook or sheet-scoped name: RefersTo, scope, and whether it resolves.

    A name that holds a constant, a formula, or an ``OFFSET(...)`` expression
    does not resolve to a range, and that is normal rather than broken -- the
    ``OFFSET``-driven names behind a scrolling chart are all of that kind.
    """
    try:
        nm = wb.Names(name)
    except Exception as exc:
        raise NamedRangeError(f"no name {name!r} in {wb.Name!r}: {exc}") from exc

    entry: dict[str, Any] = {"name": _try(nm, "Name", name)}
    entry["refers_to"] = _try(nm, "RefersTo")
    entry["visible"] = bool(_try(nm, "Visible", True))

    parent = _try(nm, "Parent")
    parent_name = _try(parent, "Name")
    entry["scope"] = "workbook" if parent_name == wb.Name else "worksheet"
    entry["scope_name"] = parent_name
    del parent

    resolved = _try_address(nm, "RefersToRange")
    entry["resolved_range"] = resolved
    entry["resolves_to_range"] = resolved is not None

    refers = str(entry["refers_to"] or "")
    entry["broken"] = "#REF" in refers or "#NAME?" in refers
    del nm
    return entry


def read_table(wb, name: str) -> dict[str, Any]:
    """One ListObject: extent, columns, row count, totals state.

    Tables are searched across every worksheet because a ListObject's name is
    workbook-unique but the collection is per sheet.
    """
    for ws in wb.Worksheets:
        try:
            lo = ws.ListObjects(name)
            sheet_name = ws.Name
        except Exception:
            del ws
            continue

        entry: dict[str, Any] = {"name": _try(lo, "Name", name), "sheet": sheet_name}
        entry["range"] = _try_address(lo, "Range")
        entry["header_range"] = _try_address(lo, "HeaderRowRange")
        entry["data_range"] = _try_address(lo, "DataBodyRange")
        entry["totals_range"] = _try_address(lo, "TotalsRowRange")
        entry["show_totals"] = bool(_try(lo, "ShowTotals", False))

        try:
            entry["row_count"] = int(lo.ListRows.Count)
        except Exception:
            entry["row_count"] = None
        try:
            entry["columns"] = [col.Name for col in lo.ListColumns]
            entry["column_count"] = len(entry["columns"])
        except Exception:
            entry["columns"] = []
            entry["column_count"] = None

        try:
            entry["has_filter"] = bool(lo.AutoFilter.FilterMode) if lo.AutoFilter else False
        except Exception:
            entry["has_filter"] = None

        del lo, ws
        return entry

    raise FrontendOpsError(f"no table named {name!r} in {wb.Name!r}")


# ------------------------------------------------------------------ writers


def write_formula(
    ws,
    address: str,
    formula: str,
    *,
    spill: str = "auto",
    calculate: bool = False,
) -> dict[str, Any]:
    """Write a formula as a formula (F5), choosing the right array semantics.

    ``spill``:

    * ``"auto"`` (default) -- write ``.Formula2``. This is the only way to store
      a dynamic-array formula intact: ``.Formula`` rewrites ``=SEQUENCE(3)`` to
      ``=@SEQUENCE(3)`` and the spill never happens. If the target currently
      holds a **legacy CSE array**, auto refuses rather than convert it.
    * ``"cse"`` -- write ``.FormulaArray`` over the whole target block, keeping
      legacy Ctrl+Shift+Enter semantics.
    * ``"never"`` -- write ``.Formula``, accepting implicit intersection. For
      when the legacy behaviour is what is actually wanted.

    Returns what was written and what the cell became, including the
    ``calculation_mode`` in force (F6). ``calculate=True`` runs a **targeted**
    ``Range.Calculate()`` -- mandatory if the caller needs the result now.
    """
    if spill not in ("auto", "cse", "never"):
        raise FrontendOpsError(f"unknown spill mode {spill!r}; expected auto, cse or never")
    if not isinstance(formula, str) or not formula.startswith("="):
        raise FrontendOpsError(
            f"{formula!r} is not a formula. write_formula writes formulas, never "
            "computed values (F5); a data-write is a different, approved thing (F3)."
        )

    _require_unprotected(ws)

    target = ws.Range(address)
    anchor = target.Cells(1, 1)
    before = _array_state(anchor)

    # Refuse silent conversions in either direction.
    if spill == "auto" and before["array_kind"] == "CSE array":
        raise SpillModeError(
            f"{ws.Name}!{_clean(str(target.Address))} currently holds a legacy CSE array "
            f"over {before['array_range']}. Writing .Formula2 would convert it to a spill. "
            "Pass spill='cse' to keep CSE semantics, or spill='never' deliberately."
        )
    if before["array_kind"] == "spilled":
        raise SpillModeError(
            f"{ws.Name}!{_clean(str(anchor.Address))} is part of a spill anchored at "
            f"{before.get('spill_parent')}; writing into it would break that spill. "
            "Write to the anchor instead."
        )

    if spill == "cse":
        target.FormulaArray = formula
    elif spill == "never":
        target.Formula = formula
    else:
        target.Formula2 = formula

    if calculate:
        target.Calculate()

    after = _array_state(anchor)
    result = {
        "sheet": ws.Name,
        "address": _clean(str(target.Address)),
        "written": formula,
        "spill_mode": spill,
        "formula": _try(anchor, "Formula"),
        "formula2": _try(anchor, "Formula2"),
        "array_kind_before": before["array_kind"],
        "array_kind_after": after["array_kind"],
        "spill_range": after.get("spill_range"),
        "calculation_mode": calculation_mode(ws.Application),
        "calculated": bool(calculate),
    }
    del anchor, target
    return result


def write_name(wb, name: str, refers_to: str, *, scope=None) -> dict[str, Any]:
    """Create or replace a workbook- or sheet-scoped name.

    ``scope=None`` makes a workbook-scoped name; passing a Worksheet object
    makes it sheet-scoped, which Excel reports as ``'Sheet Name'!TheName``.

    An existing name of the same scope is replaced -- Excel's own ``Names.Add``
    does that, and pretending otherwise would just hide it.
    """
    if not refers_to.startswith("="):
        raise NamedRangeError(
            f"RefersTo must be a formula starting with '=', got {refers_to!r}"
        )

    existed = True
    try:
        read_name(wb, name)
    except NamedRangeError:
        existed = False

    owner = wb if scope is None else scope
    if scope is not None:
        _require_unprotected(scope)

    try:
        owner.Names.Add(Name=name, RefersTo=refers_to)
    except Exception as exc:
        raise NamedRangeError(f"could not add name {name!r} -> {refers_to!r}: {exc}") from exc

    lookup = name if scope is None else f"'{scope.Name}'!{name}"
    try:
        written = read_name(wb, lookup)
    except NamedRangeError:
        written = read_name(wb, name)

    written["replaced_existing"] = existed
    written["calculation_mode"] = calculation_mode(wb.Application)
    return written


def delete_name(wb, name: str) -> dict[str, Any]:
    """Delete a name, reporting what it referred to.

    The RefersTo is captured *before* the delete: after it, the name is gone and
    there is nothing left to report, which makes an unwanted deletion hard to
    describe. Deleting a name is a structural edit -- every formula referring to
    it becomes ``#NAME?`` -- so F7 applies at the change-set level.
    """
    before = read_name(wb, name)
    try:
        wb.Names(before["name"]).Delete()
    except Exception as exc:
        raise NamedRangeError(f"could not delete name {name!r}: {exc}") from exc

    still_there = True
    try:
        read_name(wb, before["name"])
    except NamedRangeError:
        still_there = False

    return {
        "name": before["name"],
        "refers_to": before["refers_to"],
        "scope": before["scope"],
        "deleted": not still_there,
    }


def resize_table(wb, table: str, new_range: str, *, allow_shrink: bool = False) -> dict[str, Any]:
    """Resize a ListObject, refusing a range that drops the header or columns.

    This guard is the ``$AP$``/``$AQ$`` lesson turned into a tool rule. That
    incident resized a table one column short; every structured
    reference past the lost column broke, and nothing complained at the time.
    So: the new range must start on the **same header row** and keep **at least
    as many columns**. ``allow_shrink=True`` is the deliberate override, and a
    change-set using it has to say why.
    """
    before = read_table(wb, table)
    ws = wb.Worksheets(before["sheet"])
    _require_unprotected(ws)

    target = ws.Range(new_range)
    new_first_row = int(target.Row)
    new_cols = int(target.Columns.Count)

    header = before.get("header_range") or ""
    current_first_row = None
    match = re.search(r"(\d+)", header)
    if match:
        current_first_row = int(match.group(1))
    current_cols = before.get("column_count")

    problems = []
    if current_first_row is not None and new_first_row != current_first_row:
        problems.append(
            f"new range starts on row {new_first_row}, but the header row is "
            f"{current_first_row} ({header}) -- the resize would drop the header"
        )
    if current_cols is not None and new_cols < current_cols:
        problems.append(
            f"new range spans {new_cols} columns against the current {current_cols} -- "
            f"{current_cols - new_cols} column(s) would be lost"
        )
    if problems and not allow_shrink:
        del target, ws
        raise TableResizeError(
            f"refusing to resize {table!r} to {new_range}: "
            + "; ".join(problems)
            + ". Pass allow_shrink=True only with an explicit, approved reason."
        )

    try:
        ws.ListObjects(before["name"]).Resize(target)
    except Exception as exc:
        del target, ws
        raise TableResizeError(f"could not resize {table!r} to {new_range}: {exc}") from exc

    del target, ws
    after = read_table(wb, before["name"])
    return {
        "table": before["name"],
        "sheet": before["sheet"],
        "range_before": before["range"],
        "range_after": after["range"],
        "columns_before": before["column_count"],
        "columns_after": after["column_count"],
        "rows_before": before["row_count"],
        "rows_after": after["row_count"],
        "forced": bool(problems),
        "calculation_mode": calculation_mode(wb.Application),
    }


def clear_range(ws, address: str, *, allow_large: bool = False) -> dict[str, Any]:
    """Clear cell **contents** over a bounded address.

    Two refusals, both earned. A whole-column address (``AQ:AQ``) and a block
    running to the bottom of the sheet (``AQ9:AQ110000``) are how a targeted
    clear turns into a data loss, so both need ``allow_large=True`` and a
    change-set that says so.

    Contents only: formats, validation and conditional formatting survive.
    ``Clear()`` would take those too, and losing a format is a silent change
    nobody approved.
    """
    bare = address.split("!")[-1].strip()
    if WHOLE_COLUMN.match(bare) or WHOLE_ROW.match(bare):
        if not allow_large:
            raise UnboundedClearError(
                f"{address!r} is a whole column/row. clear_range takes bounded "
                "addresses; pass allow_large=True only with an approved reason."
            )

    _require_unprotected(ws)

    target = ws.Range(address)
    rows = int(target.Rows.Count)
    cols = int(target.Columns.Count)
    if rows > MAX_CLEAR_ROWS and not allow_large:
        del target
        raise UnboundedClearError(
            f"{address!r} spans {rows} rows, over the {MAX_CLEAR_ROWS} limit. "
            "A targeted clear does not need that many; pass allow_large=True "
            "only with an approved reason."
        )

    cleared = _clean(str(target.Address))
    non_empty_before = 0
    try:
        non_empty_before = int(ws.Application.WorksheetFunction.CountA(target))
    except Exception:
        non_empty_before = -1

    target.ClearContents()

    result = {
        "sheet": ws.Name,
        "address": cleared,
        "rows": rows,
        "columns": cols,
        "non_empty_before": non_empty_before,
        "contents_only": True,
        "forced": bool(allow_large),
        "calculation_mode": calculation_mode(ws.Application),
    }
    del target
    return result
