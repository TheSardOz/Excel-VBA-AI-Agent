"""Read-only range capture and cell-for-cell comparison.

Built for the CS-2 acceptance test: prove a rewritten procedure produces
byte-identical output by capturing the same ranges before and after, then
diffing them. Nothing here opens a workbook writable, and nothing here runs a
macro.

    from tools.range_capture import capture_ranges, load_capture, diff_captures

    cap = capture_ranges("scratch.xlsb", {"Sheet1": ["C9:E200"]})
    report = diff_captures(load_capture(a), load_capture(b))

**Captures hold real cell values** -- order IDs, prices, P&L. They are written
to ``captures/`` which is gitignored, and :func:`capture_path` refuses to write
anywhere inside the repo except there (hard rule 10). Never commit one.

Comparison is exact by default. ``tolerance`` enables a *relative* comparison
for floats, for the one case that legitimately needs it: a sum accumulated in a
different order can differ in the last ULP. Text, blanks and errors are always
compared exactly -- a tolerance never makes ``"Volume"`` equal ``12``.
"""

from __future__ import annotations

# tools/inspect.py shadows the stdlib `inspect` module for anything run out of
# tools/. Drop tools/ from the front of sys.path before importing anything else.
import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
if sys.path and os.path.abspath(sys.path[0] or os.getcwd()) == _HERE:
    sys.path[0] = os.path.dirname(_HERE)

import json  # noqa: E402
import logging  # noqa: E402
import math  # noqa: E402
import time  # noqa: E402
from pathlib import Path  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.excel_session import ExcelSession  # noqa: E402
from tools.inspect_workbook import to_jsonable  # noqa: E402

log = logging.getLogger(__name__)

PROJECT_ROOT = Path(__file__).resolve().parents[1]
CAPTURES_DIR = PROJECT_ROOT / "captures"


class CaptureError(RuntimeError):
    """A capture could not be taken, read, or compared."""


def capture_path(name: str, captures_dir: str | os.PathLike[str] | None = None) -> Path:
    """Resolve where a capture may be written.

    Inside the repo the only permitted destination is ``captures/`` -- captures
    carry real cell values and must never reach git (hard rule 10). Paths
    outside the repo (a temp directory, say) are allowed and left alone.
    """
    root = Path(captures_dir) if captures_dir else CAPTURES_DIR
    root = root.expanduser().resolve()
    inside_repo = _is_inside(root, PROJECT_ROOT)
    if inside_repo and not _is_inside(root, CAPTURES_DIR):
        raise CaptureError(
            f"refusing to write a capture to {root}: inside the repo, captures may "
            f"only go to {CAPTURES_DIR} (gitignored). Captures hold real cell "
            "values -- hard rule 10."
        )
    root.mkdir(parents=True, exist_ok=True)
    return root / (name if name.endswith(".json") else f"{name}.json")


def _is_inside(path: Path, parent: Path) -> bool:
    try:
        return path.resolve().is_relative_to(parent.resolve())
    except AttributeError:  # pragma: no cover -- Python < 3.9
        return str(path.resolve()).startswith(str(parent.resolve()))


def _as_grid(block) -> list[list]:
    """Normalise a ``Range.Value`` result to a 2D list.

    COM hands back a scalar for a single cell and a 1-tuple-of-tuples for a
    single row or column, so every caller would otherwise need this dance.
    """
    if isinstance(block, tuple):
        rows = []
        for row in block:
            rows.append(list(row) if isinstance(row, tuple) else [row])
        return rows
    return [[block]]


def capture_ranges(
    workbook_path: str | os.PathLike[str],
    ranges: dict[str, list[str]],
    *,
    out_path: str | os.PathLike[str] | None = None,
    label: str = "",
    include_formulas: bool = False,
) -> dict:
    """Capture the values of named ranges from a workbook, read-only.

    ``ranges`` maps sheet name -> list of A1 addresses. Every address is read as
    one block (never cell by cell -- per-cell COM is ~175x slower).

    Returns the capture dict; also writes it to ``out_path`` when given.
    """
    source = Path(workbook_path).expanduser().resolve()
    captured: dict[str, dict] = {}

    with ExcelSession() as session:
        wb = session.open_workbook(source)
        for sheet, addresses in ranges.items():
            ws = wb.Worksheets(sheet)
            per_sheet: dict[str, dict] = {}
            for address in addresses:
                rng = ws.Range(address)
                entry = {
                    "address": str(rng.Address),
                    "values": [[to_jsonable(v) for v in row] for row in _as_grid(rng.Value)],
                }
                if include_formulas:
                    entry["formulas"] = [
                        [to_jsonable(v) for v in row] for row in _as_grid(rng.Formula)
                    ]
                per_sheet[address] = entry
                rng = None
            captured[sheet] = per_sheet
            ws = None
        wb = None

    capture = {
        "schema": 1,
        "workbook": source.name,
        "workbook_path": str(source),
        "label": label,
        "captured_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "ranges": captured,
    }

    if out_path is not None:
        target = Path(out_path)
        if target.parent != Path("."):
            target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(json.dumps(capture, indent=2), encoding="utf-8")
        log.warning("capture written: %s", target)
    return capture


def load_capture(path: str | os.PathLike[str]) -> dict:
    """Read a capture written by :func:`capture_ranges`."""
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    if data.get("schema") != 1:
        raise CaptureError(f"{path}: unknown capture schema {data.get('schema')!r}")
    return data


def cells_equal(a, b, tolerance: float | None = None) -> bool:
    """Compare two captured cell values.

    Exact by default. ``tolerance`` is a *relative* bound applied only when both
    sides are real numbers -- text, blanks and error strings are always compared
    exactly, and a number is never equal to the text of that number.
    """
    if a is None and b is None:
        return True
    a_num = isinstance(a, (int, float)) and not isinstance(a, bool)
    b_num = isinstance(b, (int, float)) and not isinstance(b, bool)
    if a_num and b_num:
        if a == b:
            return True
        if tolerance is None:
            return False
        if math.isnan(a) or math.isnan(b):
            return False
        scale = max(abs(a), abs(b), 1.0)
        return abs(a - b) <= tolerance * scale
    return a == b


def diff_captures(
    before: dict, after: dict, *, tolerance: float | None = None, max_report: int = 50
) -> dict:
    """Cell-for-cell comparison of two captures.

    Returns a report: per-range cell counts, mismatch counts, and the first
    ``max_report`` mismatches with their addresses and both values. Structural
    differences (a range present in one side only, or a different shape) are
    reported as such rather than silently skipped.
    """
    report = {
        "identical": True,
        "tolerance": tolerance,
        "cells_compared": 0,
        "mismatches": 0,
        "structural": [],
        "examples": [],
        "ranges": {},
    }

    sheets = sorted(set(before["ranges"]) | set(after["ranges"]))
    for sheet in sheets:
        b_sheet = before["ranges"].get(sheet)
        a_sheet = after["ranges"].get(sheet)
        if b_sheet is None or a_sheet is None:
            report["structural"].append(
                f"sheet {sheet!r} present only in {'after' if b_sheet is None else 'before'}"
            )
            report["identical"] = False
            continue

        for address in sorted(set(b_sheet) | set(a_sheet)):
            b_entry, a_entry = b_sheet.get(address), a_sheet.get(address)
            if b_entry is None or a_entry is None:
                report["structural"].append(
                    f"{sheet}!{address} present only in "
                    f"{'after' if b_entry is None else 'before'}"
                )
                report["identical"] = False
                continue

            b_grid, a_grid = b_entry["values"], a_entry["values"]
            if len(b_grid) != len(a_grid) or any(
                len(rb) != len(ra) for rb, ra in zip(b_grid, a_grid)
            ):
                report["structural"].append(
                    f"{sheet}!{address} shape differs: "
                    f"{len(b_grid)} rows vs {len(a_grid)} rows"
                )
                report["identical"] = False
                continue

            compared = mismatched = 0
            first_row, first_col = _anchor(b_entry["address"])
            for r, (row_b, row_a) in enumerate(zip(b_grid, a_grid)):
                for c, (vb, va) in enumerate(zip(row_b, row_a)):
                    compared += 1
                    if cells_equal(vb, va, tolerance):
                        continue
                    mismatched += 1
                    if len(report["examples"]) < max_report:
                        report["examples"].append({
                            "sheet": sheet,
                            "cell": f"{_col_letters(first_col + c)}{first_row + r}",
                            "before": vb,
                            "after": va,
                        })
            report["ranges"][f"{sheet}!{address}"] = {
                "cells": compared,
                "mismatches": mismatched,
            }
            report["cells_compared"] += compared
            report["mismatches"] += mismatched
            if mismatched:
                report["identical"] = False

    return report


def _anchor(address: str) -> tuple[int, int]:
    """Top-left (row, column index) of an absolute address like ``$CH$9:$CJ$200``."""
    first = address.split(":")[0].replace("$", "")
    letters = "".join(ch for ch in first if ch.isalpha())
    digits = "".join(ch for ch in first if ch.isdigit())
    col = 0
    for ch in letters.upper():
        col = col * 26 + (ord(ch) - ord("A") + 1)
    return int(digits or 1), col or 1


def _col_letters(index: int) -> str:
    """1 -> A, 79 -> CA, 86 -> CH."""
    letters = ""
    while index > 0:
        index, rem = divmod(index - 1, 26)
        letters = chr(ord("A") + rem) + letters
    return letters


def format_report(report: dict) -> str:
    """Human-readable summary of :func:`diff_captures`."""
    lines = []
    verdict = "IDENTICAL" if report["identical"] else "DIFFERENT"
    tol = report["tolerance"]
    lines.append(
        f"{verdict}: {report['cells_compared']} cells compared, "
        f"{report['mismatches']} mismatch(es)"
        + (f", relative tolerance {tol:g}" if tol else ", exact comparison")
    )
    for name, stats in sorted(report["ranges"].items()):
        lines.append(f"  {name:<28} {stats['cells']:>7} cells, {stats['mismatches']} mismatch(es)")
    for note in report["structural"]:
        lines.append(f"  STRUCTURAL: {note}")
    for ex in report["examples"]:
        lines.append(f"    {ex['sheet']}!{ex['cell']}: {ex['before']!r} -> {ex['after']!r}")
    return "\n".join(lines)
