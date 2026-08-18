"""CLI: print a workbook's structure and write it to metadata/.

    python tools/inspect.py workbooks/MyFile.xlsm
    python tools/inspect.py workbooks/MyFile.xlsb --range "Sheet1!A1:D20"
    python tools/inspect.py workbooks/MyFile.xls --no-formulas --quiet

Read-only. Opens through :class:`tools.excel_session.ExcelSession`, so macros
are force-disabled and the workbook is opened ReadOnly.
"""

from __future__ import annotations

# This file is named inspect.py and therefore shadows the stdlib `inspect`
# module for anything run out of tools/. Drop tools/ from the front of
# sys.path before importing anything else.
import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
if sys.path and os.path.abspath(sys.path[0] or os.getcwd()) == _HERE:
    sys.path[0] = os.path.dirname(_HERE)

import argparse  # noqa: E402
import logging  # noqa: E402
from pathlib import Path  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.excel_session import (  # noqa: E402
    SUPPORTED_EXTENSIONS,
    ExcelSessionError,
    session_scope,
)
from tools.inspect_workbook import (  # noqa: E402
    DEFAULT_MAX_CELLS,
    inspect_workbook,
    read_range,
    write_metadata,
)



def _rule(title: str) -> None:
    print(f"\n{title}")
    print("-" * len(title))


def print_report(report: dict, *, all_shapes: bool = False) -> None:
    wb = report["workbook"]
    summary = report["summary"]

    _rule("WORKBOOK")
    print(f"  name        {wb['name']}")
    print(f"  path        {wb['path']}")
    print(f"  read-only   {wb['read_only']}")
    print(f"  format      {wb.get('file_format')}")
    print(f"  VBA project {wb.get('has_vb_project')}")

    _rule(f"WORKSHEETS ({summary['worksheets']})")
    print(f"  {'#':>3}  {'name':<24} {'visibility':<12} {'used range':<16} {'rows':>7} {'cols':>5} {'tbl':>4}")
    for s in report["worksheets"]:
        flag = " [protected]" if s.get("protection", {}).get("contents") else ""
        print(
            f"  {s['index']:>3}  {s['name']:<24} {s['visibility']:<12} "
            f"{str(s.get('used_range')):<16} {s.get('rows', 0):>7} "
            f"{s.get('columns', 0):>5} {str(s.get('table_count')):>4}{flag}"
        )
    print(
        f"  -> {summary['worksheets_hidden']} hidden, "
        f"{summary['worksheets_very_hidden']} very hidden, "
        f"{summary['worksheets_protected']} protected"
    )

    _rule(f"NAMED RANGES ({summary['named_ranges']})")
    print(
        f"  {summary['named_ranges_user']} user-defined, "
        f"{summary['named_ranges_builtin']} Excel-internal, "
        f"{summary['named_ranges_broken']} broken/unresolvable"
    )
    for n in report["named_ranges"]:
        if n.get("builtin"):
            continue
        marks = []
        if n.get("broken"):
            marks.append("BROKEN")
        if not n.get("resolves_to_range"):
            marks.append("not a range")
        if not n.get("visible", True):
            marks.append("hidden")
        suffix = f"  <{', '.join(marks)}>" if marks else ""
        scope = n.get("scope_name") if n.get("scope") == "worksheet" else "workbook"
        print(f"  {str(n['name']):<32} [{scope}] {n.get('refers_to')}{suffix}")

    _rule(f"TABLES ({summary['tables']})")
    for t in report["tables"]:
        print(
            f"  {str(t.get('name')):<26} {t['sheet']!r} {t.get('range')} "
            f"rows={t.get('row_count')} cols={t.get('column_count')} "
            f"totals={t.get('show_totals')}"
        )
        if t.get("columns"):
            print(f"      {', '.join(t['columns'])}")

    if "formulas" in report:
        _rule("FORMULAS")
        for sheet, info in report["formulas"].items():
            if info.get("unavailable"):
                print(f"  {sheet:<24} -- {info['unavailable']}")
            else:
                print(f"  {sheet:<24} {info['count']} formula cells")

    if report.get("schema_version", 1) >= 2:
        print_objects(report, all_shapes=all_shapes)


def print_objects(report: dict, *, all_shapes: bool = False) -> None:
    """Shapes/OnAction, pivot recipes, slicers and chart series.

    Shapes are filtered to the wired ones by default -- a button is a shape
    with an ``OnAction`` -- because the full inventory runs to hundreds of
    decorative rectangles. ``--all-shapes`` prints everything.
    """
    summary = report["summary"]

    _rule(
        f"SHAPES ({summary['shapes']}: {summary['shapes_top_level']} top-level, "
        f"{summary['shapes_grouped']} inside groups)"
    )
    print(
        f"  {summary['shapes_with_on_action']} wired to a macro, "
        f"{summary['shapes_form_controls']} form controls, "
        f"{summary['shapes_activex']} ActiveX"
    )
    for sheet in report["worksheets"]:
        shapes = sheet.get("shapes") or []
        shown = shapes if all_shapes else [s for s in shapes if s.get("on_action")]
        if not shown:
            continue
        print(f"\n  {sheet['name']}  ({len(shapes)} shapes, {len(shown)} shown)")
        for s in shown:
            where = f"{s.get('container') or ''}{s.get('name')}"
            cell = s.get("top_left_cell") or "?"
            print(f"    {where:<46} @{cell:<7} [{s.get('shape_type')}]")
            if s.get("on_action"):
                module = s.get("on_action_module")
                target = f"{module}.{s['on_action_procedure']}" if module else s["on_action_procedure"]
                print(f"        -> {target}")
            if s.get("text"):
                print(f"        text {s['text'][:60]!r}")
            control = s.get("control")
            if control:
                bits = ", ".join(f"{k}={v}" for k, v in control.items() if k != "family")
                print(f"        {control.get('family')}: {bits}")

    print(f"\n  macros reachable from a shape ({len(summary['on_action_procedures'])}):")
    for name in summary["on_action_procedures"]:
        print(f"    {name}")

    _rule(f"PIVOT TABLES ({summary['pivot_tables']})")
    for p in report["pivot_tables"]:
        print(
            f"  {str(p.get('name')):<30} {p['sheet']!r} at {p.get('location')} "
            f"<- {p.get('source_data')}"
        )
        for key, label in (
            ("row_fields", "rows"),
            ("column_fields", "cols"),
            ("filter_fields", "filters"),
        ):
            fields = p.get(key) or []
            if fields:
                print(f"      {label:<8} {', '.join(str(f.get('name')) for f in fields)}")
        data_fields = p.get("data_fields") or []
        if data_fields:
            rendered = ", ".join(
                f"{f.get('name')} = {f.get('function')} of {f.get('source_name')}"
                for f in data_fields
            )
            print(f"      data     {rendered}")
        calculated = p.get("calculated_fields") or []
        if calculated:
            for f in calculated:
                print(f"      calc     {f.get('name')} {f.get('formula')}")

    _rule(f"SLICERS ({summary['slicers']} on {summary['slicer_caches']} caches)")
    for c in report["slicer_caches"]:
        print(
            f"  {str(c.get('name')):<34} field={c.get('source_field')!r} "
            f"drives {c.get('pivot_table_count')} pivots  "
            f"{'FILTERED' if c.get('filtered') else 'unfiltered'}"
        )
        for sl in c.get("slicers") or []:
            print(f"      {str(sl.get('name')):<28} {sl.get('sheet')!r} caption={sl.get('caption')!r}")

    _rule(f"CHARTS ({summary['charts']}, {summary['chart_series']} series)")
    for ch in report["charts"]:
        print(
            f"  {str(ch.get('name')):<30} {str(ch.get('sheet')):<18} "
            f"{ch.get('chart_type')} ({ch.get('series_count')} series)"
        )
        for sr in ch.get("series") or []:
            print(f"      {sr.get('formula')}")


def print_range(result: dict) -> None:
    _rule(f"RANGE {result['sheet']}!{result['requested_range']}")
    if result["truncated"]:
        print(
            f"  NOTE: {result['total_cells']} cells requested; "
            f"truncated to {result['read_range']}"
        )
    print(f"  {result['non_empty_cells']} non-empty cells\n")
    for c in result["cells"]:
        kind = "formula" if c["has_formula"] else "value"
        print(f"  {c['address']:<8} [{kind}]")
        if c["has_formula"]:
            print(f"      formula  {c['formula']}")
            print(f"      result   {c['value']!r}")
        else:
            print(f"      value    {c['value']!r}")
        print(f"      format   {c['number_format']!r}")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Inspect an Excel workbook (read-only).")
    parser.add_argument("workbook", help=f"path to a workbook ({', '.join(SUPPORTED_EXTENSIONS)})")
    parser.add_argument(
        "--range",
        dest="cell_range",
        metavar="SHEET!A1:B2",
        help="also read this range and show value / formula / format per cell",
    )
    parser.add_argument(
        "--max-cells",
        type=int,
        default=DEFAULT_MAX_CELLS,
        help=f"cap for --range (default {DEFAULT_MAX_CELLS})",
    )
    parser.add_argument("--no-formulas", action="store_true", help="skip formula sampling")
    parser.add_argument(
        "--no-objects",
        action="store_true",
        help="skip shapes / pivots / slicers / charts (writes a schema-1 report)",
    )
    parser.add_argument(
        "--all-shapes",
        action="store_true",
        help="print every shape, not only the ones wired to a macro",
    )
    parser.add_argument(
        "--with-values",
        action="store_true",
        help="ALSO write a full-value copy to metadata/local/<name>-structure.local.json "
        "(gitignored). The tracked metadata/<name>-structure.json is always redacted.",
    )
    # Redaction is now the default and cannot be turned off for the tracked
    # file, so the old flag is a no-op. Accepted quietly so muscle memory and
    # any existing scripts keep working.
    parser.add_argument("--no-values", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--quiet", action="store_true", help="write JSON only, no report")
    parser.add_argument("-v", "--verbose", action="store_true", help="debug logging")
    args = parser.parse_args(argv)

    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.WARNING,
        format="%(levelname)s %(name)s: %(message)s",
    )

    source = Path(args.workbook)
    try:
        with session_scope() as session:
            wb = session.open_workbook(source)
            report = inspect_workbook(
                wb,
                formula_samples=not args.no_formulas,
                objects=not args.no_objects,
            )

            range_result = None
            if args.cell_range:
                sheet_name, _, addr = args.cell_range.rpartition("!")
                if not sheet_name:
                    print("--range needs a sheet: \"Sheet1!A1:B5\"", file=sys.stderr)
                    return 2
                ws = wb.Worksheets(sheet_name.strip("'"))
                range_result = read_range(ws, addr, max_cells=args.max_cells)
                report["range_read"] = range_result

            if session.warnings:
                report["session_warnings"] = list(session.warnings)
    except ExcelSessionError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    tracked, local_path = write_metadata(
        report, source.stem, with_values=args.with_values
    )

    if not args.quiet:
        print_report(report, all_shapes=args.all_shapes)
        if range_result:
            print_range(range_result)

    print(f"\nStructure written to {_shown(tracked)} (values redacted)")
    if local_path is not None:
        print(f"Full values written to {_shown(local_path)} (gitignored, do not commit)")
    if args.no_values:
        print("NOTE: --no-values is now the default and can be omitted.")
    for warning in report.get("session_warnings", []):
        print(f"WARNING: {warning}")
    return 0


def _shown(path: Path) -> Path:
    cwd = Path.cwd()
    return path.relative_to(cwd) if path.is_relative_to(cwd) else path


if __name__ == "__main__":
    raise SystemExit(main())
