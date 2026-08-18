"""CLI: show what a change-set would do. Writes nothing to the workbook.

    python tools/propose.py "workbooks/MyFile.xlsb" changes/pending/my-change.json

This is spec §16's dry-run made concrete, and the first half of write-safety
rule 1. The agent's job around it:

  1. build the change-set,
  2. run this,
  3. show the user the summary and diff,
  4. **STOP** until the user approves in conversation.

Nothing here opens a workbook writable. The predicted diff is written back into
the change-set so ``apply.py`` can verify against exactly what was approved.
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

from tools.changeset import (  # noqa: E402
    ChangeSetError,
    build_diffs,
    is_cross_layer,
    load_changeset,
    save_changeset,
    summarise_edits,
    summarise_frontend_edits,
)
from tools.excel_session import session_scope  # noqa: E402


def _rule(title: str) -> None:
    print(f"\n{title}")
    print("-" * len(title))


def print_proposal(changeset: dict, diff: str, frontend_diff: str = "") -> None:
    vba_edits = changeset.get("edits") or []
    frontend_edits = changeset.get("frontend_edits") or []

    print("=" * 72)
    kind = "CROSS-LAYER CHANGE" if is_cross_layer(changeset) else "PROPOSED CHANGE"
    print(f"{kind}: {changeset['workbook']}")
    print("=" * 72)

    _rule(f"SUMMARY - {changeset['workbook']}")
    print(f"  id        {changeset['id']}")
    print(f"  schema    {changeset.get('schema')}")
    print(f"  workbook  {changeset['workbook_path']}")
    print(f"  created   {changeset['created']}")
    print(f"\n  {changeset['summary']}")

    if is_cross_layer(changeset):
        print(
            "\n  This change-set carries BOTH layers. They are one unit (F4):\n"
            "  approving it approves both, apply performs VBA first then the\n"
            "  frontend, and a mismatch on either layer stops everything."
        )

    if vba_edits:
        _rule(f"VBA EDITS ({len(vba_edits)})")
        for line in summarise_edits(changeset):
            print(f"  - {line}")

    if frontend_edits:
        _rule(f"FRONTEND EDITS ({len(frontend_edits)})")
        for line in summarise_frontend_edits(changeset):
            print(f"  - {line}")

    _rule("VBA DIFF AGAINST CURRENT EXPORT")
    if not diff.strip():
        print("  (no change -- the VBA export is untouched by this change-set)")
    else:
        for line in diff.splitlines():
            print(f"  {line}")

    if frontend_edits:
        _rule("FRONTEND DIFF (predicted structure delta)")
        if not frontend_diff.strip():
            print("  (no change -- the edits produce an identical frontend state)")
        else:
            for line in frontend_diff.splitlines():
                print(f"  {line}")
        print(
            "\n  What this prediction does NOT cover: formula *results*. Computing\n"
            "  one needs a recalculation that has not happened, so the prediction is\n"
            "  formulas-as-text and structure only (F6 applies at apply time). No\n"
            "  cell values are captured here at all -- change-sets are tracked in\n"
            "  Git and a workbook may hold real business data (hard rule 10)."
        )

    files = sorted(
        line.split("b/", 1)[1].strip()
        for line in diff.splitlines()
        if line.startswith("+++ b/")
    )
    _rule("IMPACT")
    print(f"  VBA files changed    {len(files)}")
    for f in files:
        print(f"    {f}")
    added = sum(1 for ln in diff.splitlines() if ln.startswith("+") and not ln.startswith("+++"))
    removed = sum(1 for ln in diff.splitlines() if ln.startswith("-") and not ln.startswith("---"))
    print(f"  VBA lines            +{added} / -{removed}")

    if frontend_edits:
        fe_added = sum(
            1 for ln in frontend_diff.splitlines()
            if ln.startswith("+") and not ln.startswith("+++")
        )
        fe_removed = sum(
            1 for ln in frontend_diff.splitlines()
            if ln.startswith("-") and not ln.startswith("---")
        )
        print(f"  frontend objects     {len(frontend_edits)} edit(s)")
        print(f"  frontend lines       +{fe_added} / -{fe_removed}")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Show what a change-set would do. Read-only."
    )
    parser.add_argument("workbook", help="workbook the change-set targets")
    parser.add_argument("changeset", help="path to the change-set JSON")
    parser.add_argument(
        "--vba-dir", help="alternate vba/ root (used by tests against scratch copies)"
    )
    parser.add_argument(
        "--no-refresh",
        action="store_true",
        help="diff against the existing export instead of re-exporting first",
    )
    parser.add_argument("-v", "--verbose", action="store_true", help="debug logging")
    args = parser.parse_args(argv)

    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.WARNING,
        format="%(levelname)s %(name)s: %(message)s",
    )

    try:
        changeset = load_changeset(args.changeset)
    except (ChangeSetError, OSError, ValueError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    target = Path(args.workbook).resolve()
    declared = Path(changeset["workbook_path"]).resolve()
    if target != declared:
        print(
            f"ERROR: change-set targets {declared}, but {target} was given. "
            "One workbook, one change-set (write-safety rule 7).",
            file=sys.stderr,
        )
        return 2

    vba_dir = Path(args.vba_dir) if args.vba_dir else None
    try:
        # One Excel for the whole proposal: the baseline export and the
        # prediction each used to boot their own (speed phase).
        with session_scope():
            diff, frontend_diff = build_diffs(
                changeset, vba_dir=vba_dir, refresh_export=not args.no_refresh
            )
    except ChangeSetError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    changeset["diff"] = diff
    if changeset.get("schema", 1) >= 2:
        changeset["frontend_diff"] = frontend_diff
    save_changeset(changeset, args.changeset)

    print_proposal(changeset, diff, frontend_diff)

    _rule("NEXT")
    print("  Nothing has been written. This workbook is unchanged.")
    print("  If you approve this change, it is applied with:")
    print(f"    python tools/apply.py {args.changeset} --approved")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
