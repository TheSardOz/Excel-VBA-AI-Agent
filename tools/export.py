"""CLI: back up a workbook, inspect its structure, and export its VBA.

    python tools/export.py "workbooks/MyFile.xlsb"
    python tools/export.py "workbooks/MyFile.xlsb" --with-values  # + local full copy

Order is fixed and non-negotiable (constraint 9): **backup first**, always,
even though this whole workflow is read-only.

Every line of output names the workbook it is acting on (CLAUDE.md workflow
rule 2 — explicit scope).
"""

from __future__ import annotations

# tools/inspect.py shadows the stdlib `inspect` module for anything run out of
# tools/. Drop tools/ from the front of sys.path before importing anything else.
import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
if sys.path and os.path.abspath(sys.path[0] or os.getcwd()) == _HERE:
    sys.path[0] = os.path.dirname(_HERE)

import argparse  # noqa: E402
import logging  # noqa: E402
from pathlib import Path  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.backup import backup_workbook  # noqa: E402
from tools.excel_session import (  # noqa: E402
    SUPPORTED_EXTENSIONS,
    ExcelSessionError,
    session_scope,
)
from tools.export_vba import export_root_for, export_vba  # noqa: E402
from tools.inspect_workbook import inspect_workbook, write_metadata  # noqa: E402
from tools.vba_reader import VBAProjectError  # noqa: E402

PROJECT_ROOT = Path(__file__).resolve().parents[1]


def _rule(title: str) -> None:
    print(f"\n{title}")
    print("-" * len(title))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Back up, inspect and export the VBA of one workbook (read-only)."
    )
    parser.add_argument("workbook", help=f"path to a workbook ({', '.join(SUPPORTED_EXTENSIONS)})")
    parser.add_argument(
        "--with-values",
        action="store_true",
        help="ALSO write a full-value copy to metadata/local/ (gitignored). The "
        "tracked metadata JSON is always redacted.",
    )
    # Redaction is the default now; the old flag is a silently-accepted no-op.
    parser.add_argument("--no-values", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument(
        "--no-backup",
        action="store_true",
        help="skip the backup step (only for repeat runs in one session)",
    )
    parser.add_argument(
        "--is-copy",
        action="store_true",
        help="required on a workbook's FIRST export. Confirms Rule #1: the file "
        "in workbooks/ is a COPY and your master lives outside this project. "
        "Not needed again once the workbook has an export tree.",
    )
    parser.add_argument(
        "--full-export",
        action="store_true",
        help="re-export every component, even ones whose exported file already "
        "matches. The default skips unchanged modules by content hash.",
    )
    parser.add_argument(
        "--no-clean",
        action="store_true",
        help="keep exported files whose components no longer exist",
    )
    parser.add_argument("-v", "--verbose", action="store_true", help="debug logging")
    args = parser.parse_args(argv)

    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.WARNING,
        format="%(levelname)s %(name)s: %(message)s",
    )

    source = Path(args.workbook)
    if not source.is_file():
        print(f"ERROR: workbook not found: {source}", file=sys.stderr)
        return 1

    print("=" * 72)
    print(f"EXPORT: {source.name}")
    print("=" * 72)

    # ---- 0. Rule #1: never work on someone's only original ------------------
    # A workbook with no export tree is one this project has never seen. That
    # is the moment to confirm it is a copy -- afterwards is too late, and a
    # backup inside the project folder is not a substitute for the user's own
    # master kept elsewhere.
    if not export_root_for(source).is_dir() and not args.is_copy:
        message = [
            "",
            f"STOP: {source.name} has no export tree, so this is its first export.",
            "",
            "  Rule #1: NEVER work on your original file. The workbook in",
            "  workbooks/ must be a COPY, with your master kept outside this",
            "  project entirely.",
            "",
            "  This tool backs up before every write, but those backups live",
            "  inside the project folder -- they are not your master copy.",
            "",
            "  If it is a copy, confirm Rule #1 and re-run with --is-copy:",
            f'    tools/export.py "{args.workbook}" --is-copy',
            "",
        ]
        print("\n".join(message), file=sys.stderr)
        return 2

    # ---- 1. backup, always first -------------------------------------------
    _rule(f"1. BACKUP - {source.name}")
    if args.no_backup:
        print("  SKIPPED (--no-backup)")
    else:
        try:
            backup_path = backup_workbook(source)
            size_mb = backup_path.stat().st_size / (1024 * 1024)
            print(f"  {source.name}")
            print(f"    -> backups/{backup_path.name}  ({size_mb:.2f} MB)")
        except Exception as exc:
            print(f"ERROR: backup of {source.name} failed: {exc}", file=sys.stderr)
            return 1

    # ---- 2 + 3. inspect and export in one session ---------------------------
    try:
        with session_scope() as session:
            wb = session.open_workbook(source)

            _rule(f"2. STRUCTURE - {source.name}")
            report = inspect_workbook(wb)
            summary = report["summary"]
            print(f"  worksheets      {summary['worksheets']} "
                  f"({summary['worksheets_very_hidden']} very hidden, "
                  f"{summary['worksheets_protected']} protected)")
            print(f"  named ranges    {summary['named_ranges']} "
                  f"({summary['named_ranges_user']} user-defined)")
            print(f"  tables          {summary['tables']}")
            print(f"  shapes          {summary['shapes']} "
                  f"({summary['shapes_grouped']} inside groups, "
                  f"{summary['shapes_with_on_action']} wired to a macro)")
            print(f"  pivot tables    {summary['pivot_tables']}")
            print(f"  slicers         {summary['slicers']} "
                  f"on {summary['slicer_caches']} caches")
            print(f"  charts          {summary['charts']} "
                  f"({summary['chart_series']} series)")

            metadata_path, local_path = write_metadata(
                report, source.stem, with_values=args.with_values
            )
            print(f"  -> metadata/{metadata_path.name} (values redacted)")
            if local_path is not None:
                print(f"  -> metadata/local/{local_path.name} (gitignored)")

            _rule(f"3. VBA EXPORT - {source.name}")
            try:
                result = export_vba(
                    wb,
                    source,
                    clean=not args.no_clean,
                    incremental=not args.full_export,
                )
            except VBAProjectError as exc:
                print(f"\nSTOP: {exc}", file=sys.stderr)
                return 1

            print(f"  project         {result['project_name']!r}")
            print(f"  components      {result['component_count']}")
            by_type: dict[str, int] = {}
            for c in result["components"]:
                by_type[c["type"]] = by_type.get(c["type"], 0) + 1
            for type_name, count in sorted(by_type.items()):
                print(f"    {type_name:<20} {count}")
            total_lines = sum(c.get("line_count") or 0 for c in result["components"])
            print(f"  total code lines {total_lines}")
            unchanged = result.get("unchanged_skipped") or []
            if unchanged:
                print(f"  unchanged        {len(unchanged)} component(s) already "
                      "current, not re-exported")

            root = export_root_for(source)
            print(f"\n  export root     vba/{root.name}/")
            for sub in ("modules", "classes", "forms", "worksheets", "workbook"):
                files = sorted(p.name for p in (root / sub).glob("*") if p.is_file())
                if files:
                    print(f"    {sub}/ ({len(files)})")
                    for f in files:
                        print(f"      {f}")

            if result["manifests"]:
                print(f"\n  form manifests   {len(result['manifests'])}")
            if result["frx_sidecars"]:
                print(f"  .frx sidecars    {len(result['frx_sidecars'])} (binary, not diffable)")
            if result["frx_preserved"]:
                print(
                    f"  .frx unchanged   {len(result['frx_preserved'])} "
                    "(kept existing bytes; .frx export is not reproducible)"
                )
            if result["stale_removed"]:
                print(f"\n  removed stale    {len(result['stale_removed'])}")
                for r in result["stale_removed"]:
                    print(f"      {r}")
            if result["export_fallbacks"]:
                print(f"\n  export fallbacks {len(result['export_fallbacks'])}")
                for f in result["export_fallbacks"]:
                    print(f"      {f['component']}: {f['note']}")
            if result["failures"]:
                print(f"\n  FAILURES         {len(result['failures'])}")
                for f in result["failures"]:
                    print(f"      {f['component']}: {f['error']}")

            warnings = list(session.warnings)
    except ExcelSessionError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    _rule(f"DONE - {source.name}")
    print(f"  {result['component_count']} components exported to vba/{export_root_for(source).name}/")
    if args.no_values:
        print("  NOTE: --no-values is now the default and can be omitted.")
    for warning in warnings:
        print(f"  WARNING: {warning}")

    return 1 if result["failures"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
