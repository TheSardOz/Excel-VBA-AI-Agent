"""CLI: apply an approved change-set, then prove it did exactly what it said.

    python tools/apply.py changes/pending/my-change.json --approved

The order is fixed:

    backup -> writable session -> edits -> save -> close
           -> re-export -> diff -> verify against the approved diff
           -> move the change-set to changes/applied/

``--approved`` is mandatory (write-safety rule 1). Without it this refuses and
writes nothing.

**Verification is the point** (rule 5). The diff produced by the real write must
equal the diff the user approved, exactly. On any mismatch this stops, reports,
and leaves everything in place for inspection — the backup taken at step one is
the way back. It never retries and never "fixes forward".

This tool does not commit. It prints the commit command so the user sees the
verification result before anything enters history.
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
    APPLIED_DIR,
    ChangeSetError,
    diff_exports,
    diff_frontend,
    diff_structure,
    export_snapshot,
    frontend_snapshot,
    frontend_targets,
    is_cross_layer,
    load_changeset,
    mask_unpredicted,
    normalise_diff,
    read_export_tree,
    save_changeset,
    stamp_result,
    structure_changed_paths,
    structure_snapshot,
    summarise_edits,
    summarise_frontend_edits,
)
from tools.excel_session import (  # noqa: E402
    WRITE,
    ExcelSessionError,
    borrowed_session,
    session_scope,
)
from tools.export_vba import export_vba  # noqa: E402
from tools.builder import add_button  # noqa: E402
from tools.frontend_ops import (  # noqa: E402
    FrontendOpsError,
    clear_range,
    delete_name,
    resize_table,
    write_formula,
    write_name,
)
from tools.vba_writer import (  # noqa: E402
    VBAWriteError,
    add_module,
    delete_module,
    replace_module_code,
    replace_procedure,
)


def _rule(title: str) -> None:
    print(f"\n{title}")
    print("-" * len(title))


def _apply_edit(wb, edit: dict, workbook_path: Path) -> dict:
    kind = edit["kind"]
    component = edit["component"]
    if kind == "replace_procedure":
        return replace_procedure(
            wb, component, edit["procedure"], edit["new_code"], workbook_path=workbook_path
        )
    if kind == "replace_module_code":
        return replace_module_code(wb, component, edit["new_code"])
    if kind == "add_module":
        return add_module(wb, component, edit["module_kind"], edit.get("new_code") or "")
    if kind == "delete_module":
        return delete_module(wb, component)
    raise ChangeSetError(f"unknown edit kind {kind!r}")


def _apply_frontend_edit(wb, edit: dict) -> dict:
    """Run one frontend primitive. Each edit *is* the call (F1's unit of work)."""
    kind = edit["kind"]
    if kind == "write_formula":
        return write_formula(
            wb.Worksheets(edit["sheet"]),
            edit["address"],
            edit["formula"],
            spill=edit.get("spill", "auto"),
            calculate=bool(edit.get("calculate", False)),
        )
    if kind == "clear_range":
        return clear_range(
            wb.Worksheets(edit["sheet"]),
            edit["address"],
            allow_large=bool(edit.get("allow_large", False)),
        )
    if kind == "write_name":
        scope = edit.get("scope")
        return write_name(
            wb,
            edit["name"],
            edit["refers_to"],
            scope=wb.Worksheets(scope) if scope else None,
        )
    if kind == "add_button":
        return add_button(
            wb.Worksheets(edit["sheet"]),
            edit["name"],
            edit["position"],
            edit["caption"],
            edit["on_action"],
        )
    if kind == "delete_name":
        return delete_name(wb, edit["name"])
    if kind == "resize_table":
        return resize_table(
            wb,
            edit["table"],
            edit["new_range"],
            allow_shrink=bool(edit.get("allow_shrink", False)),
        )
    raise ChangeSetError(f"unknown frontend edit kind {kind!r}")


def _describe_frontend_result(edit: dict, outcome: dict) -> str:
    kind = edit["kind"]
    if kind == "write_formula":
        return (
            f"write_formula  {outcome['sheet']}!{outcome['address']}"
            f" -> {outcome['formula2'] or outcome['formula']}"
            f" (array={outcome['array_kind_after']}, calc={outcome['calculation_mode']})"
        )
    if kind == "clear_range":
        return (
            f"clear_range    {outcome['sheet']}!{outcome['address']}"
            f" ({outcome['rows']}x{outcome['columns']}, contents only)"
        )
    if kind == "add_button":
        return (
            f"add_button     {outcome['sheet']}!{outcome['name']}"
            f" at {outcome['anchor']} -> {outcome['on_action']}"
            f" ({outcome['caption']!r})"
        )
    if kind == "write_name":
        return f"write_name     {outcome['name']} -> {outcome['refers_to']}"
    if kind == "delete_name":
        return f"delete_name    {outcome['name']} (was {outcome['refers_to']})"
    return (
        f"resize_table   {outcome['table']}"
        f" {outcome['range_before']} -> {outcome['range_after']}"
        f" ({outcome['columns_after']} cols, {outcome['rows_after']} rows)"
    )


def main(argv: list[str] | None = None) -> int:
    """Run the whole apply on ONE Excel instance (speed phase).

    Every step of an apply -- baseline export, baseline snapshot, the write,
    the verification re-export and re-inspection -- used to boot and quit its
    own Excel. They now share one, torn down here with the same guarantees as
    before. ``--no-warm-session`` restores the old behaviour, which is what
    the benchmark compares against.
    """
    raw = list(sys.argv[1:] if argv is None else argv)
    if "--no-warm-session" in raw:
        return _main(argv)
    with session_scope():
        return _main(argv)


def _main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Apply an approved change-set to its workbook, then verify."
    )
    parser.add_argument("changeset", help="path to the change-set JSON")
    parser.add_argument(
        "--approved",
        action="store_true",
        help="required. Confirms the user approved this exact change-set in "
        "conversation (write-safety rule 1).",
    )
    parser.add_argument(
        "--vba-dir", help="alternate vba/ root (used by tests against scratch copies)"
    )
    parser.add_argument(
        "--applied-dir", help="alternate changes/applied/ root (tests)"
    )
    parser.add_argument(
        "--backups-dir",
        help="alternate backups/ root. Tests point this at a temp directory so a "
        "run against a scratch copy never lands in the project's real backups/.",
    )
    parser.add_argument(
        "--no-structure-check",
        action="store_true",
        help="skip the wider, informative structure inspection. It never blocks an "
        "apply, but it is the only thing that sees a side effect outside the "
        "objects the change-set named -- skip it only when the extra pass is too "
        "slow to bear.",
    )
    parser.add_argument(
        "--no-warm-session",
        action="store_true",
        help="boot a separate Excel for each step, as this tool did before the "
        "speed phase. Slower; kept so the warm path can be measured against it.",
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

    workbook_path = Path(changeset["workbook_path"])

    if not args.approved:
        print("=" * 72)
        print(f"REFUSING TO APPLY: {changeset['workbook']}")
        print("=" * 72)
        print(f"\n  change-set {changeset['id']}")
        print(f"  {changeset['summary']}\n")
        for line in summarise_edits(changeset):
            print(f"    - {line}")
        for line in summarise_frontend_edits(changeset):
            print(f"    - [frontend] {line}")
        print(
            "\n  This change-set has not been marked approved, so nothing was written.\n"
            "  Write-safety rule 1: no silent writes -- every modification needs\n"
            "  explicit user approval in conversation first.\n\n"
            f"  Review it:  python tools/propose.py {changeset['workbook_path']} {args.changeset}\n"
            f"  Then apply: python tools/apply.py {args.changeset} --approved"
        )
        return 2

    approved_diff = changeset.get("diff")
    if approved_diff is None:
        print(
            "ERROR: this change-set has no approved diff. Run tools/propose.py "
            "first so there is something to verify against (write-safety rule 5).",
            file=sys.stderr,
        )
        return 2

    frontend_edits = changeset.get("frontend_edits") or []
    approved_frontend_diff = changeset.get("frontend_diff")
    if frontend_edits and approved_frontend_diff is None:
        print(
            "ERROR: this change-set has frontend edits but no approved frontend "
            "diff. Run tools/propose.py first -- a frontend change is verified by "
            "re-inspecting, not by re-exporting (F2), so there is nothing here to "
            "verify against.",
            file=sys.stderr,
        )
        return 2

    vba_dir = Path(args.vba_dir) if args.vba_dir else None

    print("=" * 72)
    print(f"APPLY: {changeset['workbook']}")
    print("=" * 72)
    print(f"\n  change-set {changeset['id']}")
    print(f"  {changeset['summary']}")
    if is_cross_layer(changeset):
        print("  CROSS-LAYER: VBA + frontend, applied and verified as one unit (F4)")

    # ---- 1. snapshot both layers we are diffing against --------------------
    _rule(f"1. BASELINE - {changeset['workbook']}")
    try:
        before = export_snapshot(workbook_path, vba_dir)
    except ExcelSessionError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    print(f"  exported {len(before)} files")

    frontend_before: dict = {}
    structure_before: dict = {}
    targets: dict = {}
    wide_net = not args.no_structure_check
    if frontend_edits or wide_net:
        try:
            targets = frontend_targets(frontend_edits) if frontend_edits else {}
            with borrowed_session() as session:
                wb = session.open_workbook(workbook_path)
                if frontend_edits:
                    frontend_before = mask_unpredicted(
                        frontend_snapshot(wb, targets), frontend_edits
                    )
                if wide_net:
                    structure_before = structure_snapshot(wb)
        except (ChangeSetError, ExcelSessionError) as exc:
            print(f"ERROR: baseline failed -- {exc}", file=sys.stderr)
            return 1
        if frontend_edits:
            print(
                f"  frontend  {len(frontend_before.get('cells', {}))} cell(s), "
                f"{len(frontend_before.get('names', {}))} name(s), "
                f"{len(frontend_before.get('tables', {}))} table(s) "
                "-- the exact-match surface"
            )
        if wide_net:
            print(
                f"  structure {structure_before['summary']['worksheets']} sheets, "
                f"{structure_before['summary']['named_ranges']} names, "
                f"{structure_before['summary']['tables']} tables "
                "-- the wider informative net"
            )

    # ---- 2. apply, inside one writable session -----------------------------
    _rule(f"2. APPLY - {changeset['workbook']}")
    results = []
    backup_path = None
    try:
        with borrowed_session() as session:
            # mode="write" takes the backup itself -- no backup, no write (rule 2).
            wb = session.open_workbook(
                workbook_path, mode=WRITE, backups_dir=args.backups_dir
            )
            backup = session.backups.get(workbook_path.resolve())
            backup_path = str(backup) if backup else None
            print(f"  backup   {backup.name if backup else '<none>'}")

            # F4: VBA first, then the frontend, then one save. Both layers land
            # together or neither does -- an edit that raises here returns before
            # the save, so the workbook on disk is untouched.
            for edit in changeset.get("edits") or []:
                outcome = _apply_edit(wb, edit, workbook_path)
                results.append(outcome)
                print(
                    f"  applied  {outcome['operation']} on {outcome['component']}"
                    f" ({outcome.get('lines_before')} -> {outcome.get('lines_after')} lines)"
                )

            for edit in frontend_edits:
                outcome = _apply_frontend_edit(wb, edit)
                results.append(outcome)
                print(f"  applied  {_describe_frontend_result(edit, outcome)}")

            session.save_workbook(wb)
            print("  saved    original format preserved")
    except (VBAWriteError, FrontendOpsError, ChangeSetError) as exc:
        print(f"\nSTOP: edit failed before saving -- {exc}", file=sys.stderr)
        print("  Nothing was saved. The workbook is unchanged.", file=sys.stderr)
        print(
            "  A cross-layer change-set is atomic (F4): because this failed before\n"
            "  the save, neither layer landed.",
            file=sys.stderr,
        )
        return 1
    except ExcelSessionError as exc:
        print(f"\nSTOP: {exc}", file=sys.stderr)
        if backup_path:
            print(f"  Backup for recovery: {backup_path}", file=sys.stderr)
        return 1

    # ---- 3. verify BOTH layers (rule 5, F2, F4) ----------------------------
    #
    # The VBA layer is verified by re-exporting; the frontend layer cannot be,
    # because a cell change leaves the export byte-identical. It is verified by
    # re-inspecting the same objects the baseline captured (F2).
    _rule(f"3. VERIFY - {changeset['workbook']}")
    with borrowed_session() as session:
        wb = session.open_workbook(workbook_path)
        export_vba(wb, workbook_path, vba_dir=vba_dir)
        frontend_after = (
            mask_unpredicted(frontend_snapshot(wb, targets), frontend_edits)
            if frontend_edits
            else {}
        )
        structure_after = structure_snapshot(wb) if wide_net else {}
    after = read_export_tree(workbook_path, vba_dir)

    actual_diff = diff_exports(before, after)
    files_changed = sorted(
        path for path in set(before) | set(after) if before.get(path) != after.get(path)
    )

    vba_ok = normalise_diff(actual_diff) == normalise_diff(approved_diff)

    # A mismatch must never rest on the incremental export gate. Re-export
    # everything unconditionally and let that be the authority: if the two
    # disagree the gate is wrong, which is a tool bug worth shouting about --
    # far better found here than trusted silently.
    export_gate = "incremental"
    if not vba_ok:
        print("  VBA        mismatch on the incremental export -- re-exporting in full")
        with borrowed_session() as session:
            wb = session.open_workbook(workbook_path)
            export_vba(wb, workbook_path, vba_dir=vba_dir, incremental=False)
        after = read_export_tree(workbook_path, vba_dir)
        actual_diff = diff_exports(before, after)
        full_ok = normalise_diff(actual_diff) == normalise_diff(approved_diff)
        files_changed = sorted(
            path for path in set(before) | set(after) if before.get(path) != after.get(path)
        )
        if full_ok:
            export_gate = "DISAGREED"
            print(
                "\n  *** the incremental export gate was WRONG ***\n"
                "  A full re-export matches the approved diff, so the change is fine\n"
                "  but the skip-unchanged gate reported a component as current when it\n"
                "  was not. That is a tooling bug: re-run with --full-export and report\n"
                "  it before trusting another incremental export.\n",
                file=sys.stderr,
            )
        else:
            export_gate = "full (confirmed)"
        vba_ok = full_ok

    print(f"  VBA        {'matches the approved diff' if vba_ok else 'MISMATCH'}")

    frontend_ok = True
    actual_frontend_diff = ""
    objects_changed: list[str] = []
    if frontend_edits:
        actual_frontend_diff = diff_frontend(frontend_before, frontend_after)
        frontend_ok = normalise_diff(actual_frontend_diff) == normalise_diff(
            approved_frontend_diff
        )
        objects_changed = _changed_objects(frontend_before, frontend_after)
        print(
            f"  frontend   {'matches the approved diff' if frontend_ok else 'MISMATCH'}"
            f"  ({len(objects_changed)} object(s) changed)"
        )

    # The wider net. Informative only -- it never changes the verdict, and it is
    # computed here so it is reported on a failure too, where a side effect is
    # exactly the context a human needs.
    structure_check = "skipped"
    structure_changed: list[str] = []
    structure_delta = ""
    if wide_net:
        structure_changed = structure_changed_paths(structure_before, structure_after)
        structure_delta = diff_structure(structure_before, structure_after)
        structure_check = "clean" if not structure_changed else "changes detected"
        print(
            f"  structure  {structure_check} "
            f"({len(structure_changed)} path(s)) -- informative, not blocking"
        )

    if not (vba_ok and frontend_ok):
        failed = [
            name
            for name, ok in (("VBA", vba_ok), ("frontend", frontend_ok))
            if not ok
        ]
        print(f"  VERIFICATION FAILED on: {', '.join(failed)}", file=sys.stderr)
        print(
            "\n"
            "  The change that landed does not match the change that was approved.\n"
            "  Nothing further will be done: the change-set stays in pending/, the\n"
            "  export reflects reality, and the pre-change backup is intact.\n",
            file=sys.stderr,
        )
        if is_cross_layer(changeset):
            print(
                "  This was a cross-layer change-set, so BOTH layers have been\n"
                "  written and saved. There is no partial acceptance (F4): the\n"
                "  whole change-set is unverified, including the layer that\n"
                "  matched.\n",
                file=sys.stderr,
            )
        print(f"  backup            {backup_path}", file=sys.stderr)
        print(f"  files changed     {files_changed}", file=sys.stderr)
        if objects_changed:
            print(f"  objects changed   {objects_changed}", file=sys.stderr)
        if not vba_ok:
            _print_diff_delta(approved_diff, actual_diff)
        if not frontend_ok:
            _print_diff_delta(
                approved_frontend_diff or "",
                actual_frontend_diff,
                layer="frontend",
            )
        _print_structure_delta(structure_changed, structure_delta)
        print(
            "\n  This is a stop-everything event (write-safety rule 5).\n"
            "  Do not retry and do not fix forward -- inspect the diff above,\n"
            "  restore from the backup if needed, and rebuild the change-set.",
            file=sys.stderr,
        )
        stamp_result(
            changeset,
            backup=backup_path,
            verification="MISMATCH",
            files_changed=files_changed,
            verification_vba="match" if vba_ok else "MISMATCH",
            verification_frontend=(
                None if not frontend_edits else ("match" if frontend_ok else "MISMATCH")
            ),
            frontend_objects_changed=objects_changed or None,
            structure_check=structure_check,
            structure_changed=structure_changed,
            export_gate=export_gate,
        )
        save_changeset(changeset, args.changeset)
        return 1

    print("  both layers match the approved change exactly"
          if frontend_edits else "  diff matches the approved change exactly")
    print(f"  files changed     {len(files_changed)}")
    for path in files_changed:
        print(f"    {path}")
    for obj in objects_changed:
        print(f"    [frontend] {obj}")

    if wide_net and structure_changed:
        _rule("WIDER STRUCTURE CHECK (informative -- did not block this apply)")
        print(
            "  The exact-match check above covers only what the change-set named.\n"
            "  A full structure inspection also moved in these places. That is often\n"
            "  expected -- a write into an empty cell grows the sheet's UsedRange --\n"
            "  but anything here that the change-set did not intend is worth a look.\n"
        )
        for entry in structure_changed[:40]:
            print(f"    {entry}")
        if len(structure_changed) > 40:
            print(f"    ... and {len(structure_changed) - 40} more")

    # ---- 4. move the change-set to applied/ --------------------------------
    _rule(f"4. RECORD - {changeset['workbook']}")
    stamp_result(
        changeset,
        backup=backup_path,
        verification="match",
        files_changed=files_changed,
        verification_vba="match" if frontend_edits else None,
        verification_frontend="match" if frontend_edits else None,
        frontend_objects_changed=objects_changed or None,
        structure_check=structure_check,
        structure_changed=structure_changed,
        export_gate=export_gate,
    )
    applied_dir = Path(args.applied_dir) if args.applied_dir else APPLIED_DIR
    applied_path = applied_dir / f"{changeset['id']}.json"
    save_changeset(changeset, applied_path)

    source_path = Path(args.changeset)
    if source_path.resolve() != applied_path.resolve():
        source_path.unlink(missing_ok=True)
    print(f"  change-set -> {applied_path}")

    _rule(f"DONE - {changeset['workbook']}")
    print("  Applied and verified. Nothing has been committed.")
    print("  Review the diff above, then commit with:\n")
    print("    git add -A && git commit -m " + _commit_message(changeset))
    return 0


def _commit_message(changeset: dict) -> str:
    edits = summarise_edits(changeset)
    head = edits[0] if len(edits) == 1 else f"{len(edits)} edits"
    return f'"Apply {head} in {Path(changeset["workbook"]).stem}"'


def _changed_objects(before: dict, after: dict) -> list[str]:
    """Which frontend objects actually moved, for the report and the stamp."""
    changed: list[str] = []
    for section in ("cells", "names", "tables"):
        old, new = before.get(section, {}), after.get(section, {})
        for key in sorted(set(old) | set(new)):
            if old.get(key) != new.get(key):
                changed.append(key)
    return changed


def _print_structure_delta(changed: list[str], delta: str) -> None:
    """The wider net, printed alongside a failure. Never a verdict of its own."""
    if not changed:
        return
    print(
        "\n  --- wider structure check (informative, did NOT cause this failure) ---",
        file=sys.stderr,
    )
    for entry in changed[:30]:
        print(f"    {entry}", file=sys.stderr)
    if len(changed) > 30:
        print(f"    ... and {len(changed) - 30} more", file=sys.stderr)


def _print_diff_delta(approved: str, actual: str, *, layer: str = "VBA") -> None:
    """Show how the actual diff departs from the approved one."""
    import difflib

    delta = difflib.unified_diff(
        normalise_diff(approved).splitlines(keepends=True),
        normalise_diff(actual).splitlines(keepends=True),
        fromfile=f"approved-{layer}-diff",
        tofile=f"actual-{layer}-diff",
        n=2,
    )
    print(
        f"\n  --- how the {layer} result differs from what was approved ---",
        file=sys.stderr,
    )
    shown = 0
    for line in delta:
        print(f"  {line.rstrip()}", file=sys.stderr)
        shown += 1
        if shown > 60:
            print("  ... (truncated)", file=sys.stderr)
            break


if __name__ == "__main__":
    raise SystemExit(main())
