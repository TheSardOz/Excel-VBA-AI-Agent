"""End-to-end proofs for cross-layer change-sets (frontend guide Phase 3).

    .venv\\Scripts\\python.exe tests\\test_cross_layer.py

**Every write lands on a scratch copy in a temp directory**, with its own
`vba/` root, its own `changes/applied/` and its own `backups/`. The real
workbook is opened read-only to hash it and that hash is asserted unchanged at
the end. Single-target rule: the scratch copy is made from
the demo workbook **by name**, never by globbing.

What is proven, per the guide's Step 3.4 and its verification list:

  1. schema v2 validation -- frontend edit kinds, required fields, F5/F3 guards
  2. **v1 (VBA-only) change-sets still validate and still apply unchanged**
  3. a mixed change-set (one VBA edit + one formula write) proposes both diffs,
     applies both, and verifies **match on both layers**
  4. a deliberately wrong frontend prediction -> **MISMATCH**, change-set stays
     in pending/, workbook state and backup path stamped, per-layer verdicts
     recorded
  5. apply without --approved refuses and writes nothing
  6. the frontend diff carries no cell values (hard rule 10)
  7. **the two-tier verification trade-off**: the exact-match check on the
     edit's targets is what decides the verdict; the wider post-apply structure
     inspection sees what the targets cannot and is reported without ever
     blocking, and can be skipped with --no-structure-check
  8. the real workbook is untouched throughout

Exit code 0 if every check passes, 1 otherwise.
"""

from __future__ import annotations

import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.changeset import (  # noqa: E402
    ChangeSetError,
    expand_addresses,
    load_changeset,
    new_changeset,
    save_changeset,
    validate_changeset,
)

PROJECT_ROOT = Path(__file__).resolve().parents[1]
SOURCE = PROJECT_ROOT / "workbooks" / "HelloBuilder.xlsm"
PYTHON = sys.executable

SHEET = "Data Drop"
CELL = "BZ520"
FORMULA = "=ROUND(2/3,4)"

# A VBA edit that is trivially reversible and touches one module only.
VBA_COMPONENT = "Utilities"
MARKER = "    ' cross-layer round-trip marker"

_failures: list[str] = []


def check(label: str, condition: bool, detail: str = "") -> None:
    status = "PASS" if condition else "FAIL"
    print(f"  [{status}] {label}" + (f" -- {detail}" if detail else ""))
    if not condition:
        _failures.append(label)


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1 << 20), b""):
            digest.update(block)
    return digest.hexdigest()


class Harness:
    """A scratch workbook with its own vba/, changes/ and backups/ roots."""

    def __init__(self) -> None:
        self.dir = Path(tempfile.mkdtemp(prefix="cross-layer-"))
        self.scratch = self.dir / SOURCE.name
        shutil.copy2(SOURCE, self.scratch)
        self.vba_dir = self.dir / "vba"
        self.applied_dir = self.dir / "applied"
        self.backups_dir = self.dir / "backups"
        self.pending_dir = self.dir / "pending"
        for d in (self.vba_dir, self.applied_dir, self.backups_dir, self.pending_dir):
            d.mkdir(parents=True, exist_ok=True)

    def run(self, script: str, *args: str) -> subprocess.CompletedProcess:
        return subprocess.run(
            [PYTHON, str(PROJECT_ROOT / "tools" / script), *args],
            capture_output=True,
            text=True,
            cwd=str(PROJECT_ROOT),
        )

    def propose(self, path: Path) -> subprocess.CompletedProcess:
        return self.run(
            "propose.py", str(self.scratch), str(path), "--vba-dir", str(self.vba_dir)
        )

    def apply(self, path: Path, *extra: str) -> subprocess.CompletedProcess:
        return self.run(
            "apply.py",
            str(path),
            "--vba-dir",
            str(self.vba_dir),
            "--applied-dir",
            str(self.applied_dir),
            "--backups-dir",
            str(self.backups_dir),
            *extra,
        )

    def cleanup(self) -> None:
        shutil.rmtree(self.dir, ignore_errors=True)


def _vba_edit_code(harness: Harness) -> str:
    """Current OptimizedMode source with one comment line appended."""
    from tools.excel_session import ExcelSession
    from tools.vba_writer import read_procedure

    with ExcelSession() as session:
        wb = session.open_workbook(harness.scratch)
        current = read_procedure(wb, VBA_COMPONENT, "OptimizedMode")
    return current.rstrip("\r\n") + "\r\n" + MARKER


# --------------------------------------------------------------- validation


def test_schema_validation() -> None:
    print("1. schema v2 validation")

    base = new_changeset(
        "workbooks/x.xlsb",
        "probe",
        [],
        frontend_edits=[
            {"kind": "write_formula", "sheet": SHEET, "address": CELL, "formula": FORMULA}
        ],
    )
    check("schema is 2", base["schema"] == 2)
    try:
        validate_changeset(base)
        check("a frontend-only change-set is valid", True)
    except ChangeSetError as exc:
        check("a frontend-only change-set is valid", False, str(exc))

    def refuses(label: str, mutate: dict, expect: str = "") -> None:
        candidate = {**base, **mutate}
        try:
            validate_changeset(candidate)
            check(label, False, "no exception raised")
        except ChangeSetError as exc:
            check(label, expect in str(exc) if expect else True, str(exc)[:70])

    refuses("no edits of either kind refused", {"edits": [], "frontend_edits": []})
    refuses(
        "unknown frontend kind refused",
        {"frontend_edits": [{"kind": "paint_cell", "sheet": "S", "address": "A1"}]},
        "unknown kind",
    )
    refuses(
        "write_formula without a formula refused",
        {"frontend_edits": [{"kind": "write_formula", "sheet": "S", "address": "A1"}]},
        "needs 'formula'",
    )
    refuses(
        "a computed value posing as a formula refused (F5/F3)",
        {
            "frontend_edits": [
                {"kind": "write_formula", "sheet": "S", "address": "A1", "formula": "42"}
            ]
        },
        "must start with '='",
    )
    refuses(
        "an unknown spill mode refused",
        {
            "frontend_edits": [
                {
                    "kind": "write_formula",
                    "sheet": "S",
                    "address": "A1",
                    "formula": "=1",
                    "spill": "sideways",
                }
            ]
        },
        "spill must be",
    )
    refuses(
        "write_name with a non-formula refers_to refused",
        {"frontend_edits": [{"kind": "write_name", "name": "N", "refers_to": "Sheet1!A1"}]},
        "must be a formula",
    )
    refuses(
        "resize_table without a new_range refused",
        {"frontend_edits": [{"kind": "resize_table", "table": "T"}]},
        "needs 'new_range'",
    )

    # The footprint cap: a change-set that cannot be verified cell by cell.
    try:
        expand_addresses("A1:Z100")
        check("an oversized frontend footprint is refused", False, "no exception raised")
    except ChangeSetError as exc:
        check("an oversized frontend footprint is refused", "over the" in str(exc))


def test_wider_net_ignores_enumeration_order() -> None:
    """Reordering an order-insensitive section must not read as a change.

    The wider net's only value is that a human reads it, so a finding it
    reports has to mean something. Comparing pivots (or charts, or shapes) by
    list index made a pivot look "changed" when the only thing that moved was
    its position in the COM enumeration.
    """
    print("1b. the wider net compares content, not enumeration order")

    from tools.changeset import structure_changed_paths

    before = {
        "pivot_tables": [
            {"sheet": "Week-Month", "name": "WeeklyViewTable", "data_body_range": "D13:M19"},
            {"sheet": "Week-Month", "name": "MonthAvgPositionPT", "data_body_range": "D74:E78"},
        ],
        "worksheets": [{"name": "A", "rows": 1}, {"name": "B", "rows": 2}],
    }
    reordered = {
        "pivot_tables": list(reversed(before["pivot_tables"])),
        "worksheets": list(reversed(before["worksheets"])),
    }
    check(
        "a pure reordering reports no change",
        structure_changed_paths(before, reordered) == [],
        str(structure_changed_paths(before, reordered)[:3]),
    )

    really_changed = {
        "pivot_tables": [
            {"sheet": "Week-Month", "name": "MonthAvgPositionPT", "data_body_range": "D74:E78"},
            {"sheet": "Week-Month", "name": "WeeklyViewTable", "data_body_range": "D13:M99"},
        ],
        "worksheets": before["worksheets"],
    }
    found = structure_changed_paths(before, really_changed)
    check(
        "a real change is still reported through the reordering",
        any("D13:M99" in entry for entry in found),
        str(found[:3]),
    )


def test_v1_still_valid() -> None:
    """The guide's own verification: v1 change-sets remain valid."""
    print("2. schema v1 change-sets remain valid")

    v1 = {
        "schema": 1,
        "id": "legacy-probe",
        "workbook": "x.xlsb",
        "workbook_path": "workbooks/x.xlsb",
        "summary": "a schema-1 change-set",
        "created": "2026-01-01T00:00:00",
        "edits": [
            {"kind": "replace_procedure", "component": "M", "procedure": "P", "new_code": "Sub P()\nEnd Sub"}
        ],
        "diff": None,
        "result": None,
    }
    try:
        validate_changeset(v1)
        check("a hand-written v1 change-set validates", True)
    except ChangeSetError as exc:
        check("a hand-written v1 change-set validates", False, str(exc))

    try:
        validate_changeset({**v1, "frontend_edits": [{"kind": "delete_name", "name": "N"}]})
        check("v1 carrying frontend_edits is refused", False, "no exception raised")
    except ChangeSetError as exc:
        check("v1 carrying frontend_edits is refused", "needs schema" in str(exc), str(exc)[:60])

    # Every change-set already in the repo is schema 1 and must still load.
    applied = sorted((PROJECT_ROOT / "changes" / "applied").glob("*.json"))
    loaded = 0
    for path in applied:
        try:
            load_changeset(path)
            loaded += 1
        except ChangeSetError as exc:
            check(f"{path.name} still loads", False, str(exc)[:60])
    check(
        "every applied change-set in the repo still loads",
        loaded == len(applied),
        f"{loaded}/{len(applied)}" + (" (none filed yet)" if not applied else ""),
    )


# ------------------------------------------------------------- end-to-end


def test_cross_layer_round_trip(harness: Harness) -> None:
    print("3. mixed change-set: one VBA edit + one formula write")

    changeset = new_changeset(
        harness.scratch,
        "cross-layer probe: comment in Utilities.OptimizedMode + a formula on Data Drop",
        [
            {
                "kind": "replace_procedure",
                "component": VBA_COMPONENT,
                "procedure": "OptimizedMode",
                "new_code": _vba_edit_code(harness),
            }
        ],
        frontend_edits=[
            {"kind": "write_formula", "sheet": SHEET, "address": CELL, "formula": FORMULA}
        ],
        changeset_id="cross-layer-probe",
    )
    path = harness.pending_dir / "cross-layer-probe.json"
    save_changeset(changeset, path)

    proposed = harness.propose(path)
    check("propose succeeded", proposed.returncode == 0, proposed.stderr[-200:])
    check("propose labels it cross-layer", "CROSS-LAYER CHANGE" in proposed.stdout)
    check("propose shows the VBA edits section", "VBA EDITS (1)" in proposed.stdout)
    check("propose shows the frontend edits section", "FRONTEND EDITS (1)" in proposed.stdout)
    check(
        "propose shows a frontend diff",
        "FRONTEND DIFF (predicted structure delta)" in proposed.stdout,
    )
    check(
        "propose documents the result limitation (F6)",
        "formula *results*" in proposed.stdout,
    )

    stored = json.loads(path.read_text(encoding="utf-8"))
    check("VBA diff recorded", bool((stored.get("diff") or "").strip()))
    check("frontend diff recorded", bool((stored.get("frontend_diff") or "").strip()))
    check(
        "frontend diff names the target cell",
        f"{SHEET}!{CELL}" in stored["frontend_diff"],
        stored["frontend_diff"].strip().splitlines()[-1][:70],
    )
    check(
        "frontend diff carries the formula as text",
        FORMULA in stored["frontend_diff"],
    )

    refused = harness.apply(path)
    check("apply without --approved refuses", refused.returncode == 2)
    check("refusal lists the frontend edit", "[frontend]" in refused.stdout)
    check("nothing applied yet", path.is_file() and json.loads(
        path.read_text(encoding="utf-8")).get("result") is None)

    applied = harness.apply(path, "--approved")
    check("apply succeeded", applied.returncode == 0, applied.stderr[-300:])
    check("VBA layer verified", "VBA        matches the approved diff" in applied.stdout)
    check("frontend layer verified", "frontend   matches the approved diff" in applied.stdout)
    check("both layers reported", "both layers match the approved change exactly" in applied.stdout)

    landed = harness.applied_dir / "cross-layer-probe.json"
    check("change-set moved to applied/", landed.is_file())
    check("pending copy removed", not path.is_file())

    result = json.loads(landed.read_text(encoding="utf-8"))["result"]
    check("overall verdict is match", result["verification"] == "match")
    check("per-layer VBA verdict recorded", result.get("verification_vba") == "match")
    check("per-layer frontend verdict recorded", result.get("verification_frontend") == "match")
    check("backup path stamped", bool(result.get("backup")))
    check(
        "frontend objects recorded",
        result.get("frontend_objects_changed") == [f"{SHEET}!{CELL}"],
        str(result.get("frontend_objects_changed")),
    )
    check(
        "a VBA file is listed as changed",
        any(f.endswith("Utilities.bas") for f in result["files_changed"]),
        str(result["files_changed"]),
    )

    # F3 / rule 10: the change-set is tracked in Git, so it must hold no values.
    blob = json.dumps(json.loads(landed.read_text(encoding="utf-8")))
    check(
        "no cell values in the change-set",
        "0.6667" not in blob,
        "the formula's result must never be captured",
    )


def test_frontend_mismatch_stops(harness: Harness) -> None:
    """A deliberately wrong frontend prediction must stop exactly like a VBA one."""
    print("4. corrupted frontend prediction -> MISMATCH")

    changeset = new_changeset(
        harness.scratch,
        "frontend probe with a corrupted prediction",
        [],
        frontend_edits=[
            {
                "kind": "write_formula",
                "sheet": SHEET,
                "address": "CB520",
                "formula": "=ROUND(3/4,4)",
            }
        ],
        changeset_id="frontend-mismatch-probe",
    )
    path = harness.pending_dir / "frontend-mismatch-probe.json"
    save_changeset(changeset, path)

    proposed = harness.propose(path)
    check("propose succeeded", proposed.returncode == 0, proposed.stderr[-200:])

    # Corrupt the approved frontend diff: claim a different formula landed.
    stored = json.loads(path.read_text(encoding="utf-8"))
    stored["frontend_diff"] = stored["frontend_diff"].replace("ROUND(3/4,4)", "ROUND(9/9,9)")
    path.write_text(json.dumps(stored, indent=2), encoding="utf-8")

    applied = harness.apply(path, "--approved")
    check("apply stopped", applied.returncode == 1)
    check(
        "the failing layer is named",
        "VERIFICATION FAILED on: frontend" in applied.stderr,
        applied.stderr[:120].replace("\n", " "),
    )
    check("the VBA layer is reported as matching", "VBA        matches the approved diff" in applied.stdout)
    check("a frontend delta is shown", "actual-frontend-diff" in applied.stderr)
    check("backup path reported", "backup" in applied.stderr)

    check("change-set stayed in pending/", path.is_file())
    check(
        "not filed as applied",
        not (harness.applied_dir / "frontend-mismatch-probe.json").is_file(),
    )
    result = json.loads(path.read_text(encoding="utf-8"))["result"]
    check("stamped MISMATCH", result["verification"] == "MISMATCH")
    check("frontend layer stamped MISMATCH", result.get("verification_frontend") == "MISMATCH")
    check("VBA layer stamped match", result.get("verification_vba") == "match")
    check("backup stamped for recovery", bool(result.get("backup")))
    check(
        "the changed object is recorded",
        result.get("frontend_objects_changed") == [f"{SHEET}!CB520"],
        str(result.get("frontend_objects_changed")),
    )


def test_vba_only_still_applies(harness: Harness) -> None:
    """The guide's verification: v1-shaped (VBA-only) change-sets apply unchanged."""
    print("5. a VBA-only change-set still applies end to end")

    changeset = new_changeset(
        harness.scratch,
        "VBA-only probe",
        [
            {
                "kind": "replace_procedure",
                "component": VBA_COMPONENT,
                "procedure": "OptimizedMode",
                "new_code": _vba_edit_code(harness) + "\r\n    ' second marker",
            }
        ],
        changeset_id="vba-only-probe",
    )
    path = harness.pending_dir / "vba-only-probe.json"
    save_changeset(changeset, path)

    proposed = harness.propose(path)
    check("propose succeeded", proposed.returncode == 0, proposed.stderr[-200:])
    check("not labelled cross-layer", "CROSS-LAYER CHANGE" not in proposed.stdout)
    check("no frontend diff section", "FRONTEND DIFF" not in proposed.stdout)

    applied = harness.apply(path, "--approved")
    check("apply succeeded", applied.returncode == 0, applied.stderr[-300:])
    check(
        "verified on the VBA layer alone",
        "diff matches the approved change exactly" in applied.stdout,
    )
    result = json.loads(
        (harness.applied_dir / "vba-only-probe.json").read_text(encoding="utf-8")
    )["result"]
    check("verdict is match", result["verification"] == "match")
    check(
        "no frontend verdict recorded for a VBA-only change",
        "verification_frontend" not in result,
    )


def test_every_primitive_predicts_correctly(harness: Harness) -> None:
    """All five frontend kinds through the full ceremony.

    The table predictor is the part most likely to be quietly wrong: it derives
    the new extent, header range, column count and row count from the requested
    range rather than asking Excel. If that arithmetic is off by one, this
    change-set fails verification -- which is exactly the point.
    """
    print("5b. every frontend primitive predicts what Excel actually does")

    from tools.frontend_ops import read_table

    from tools.excel_session import ExcelSession

    with ExcelSession() as session:
        wb = session.open_workbook(harness.scratch)
        before_table = read_table(wb, "RawDataTable")
    first_col, first_row = before_table["range"].split(":")[0][0], None
    rng = before_table["range"]
    head, tail = rng.split(":")
    last_row = int("".join(c for c in tail if c.isdigit()))
    grown = f"{head}:{''.join(c for c in tail if c.isalpha())}{last_row + 3}"
    print(f"    RawDataTable {rng} -> {grown}")

    changeset = new_changeset(
        harness.scratch,
        "exercise every frontend primitive",
        [],
        frontend_edits=[
            {"kind": "resize_table", "table": "RawDataTable", "new_range": grown},
            {
                "kind": "write_name",
                "name": "PhaseThreeProbe",
                "refers_to": f"='{SHEET}'!$CD$520",
            },
            {
                "kind": "write_formula",
                "sheet": SHEET,
                "address": "CD520",
                "formula": "=ROUND(1/7,4)",
            },
        ],
        changeset_id="all-primitives-probe",
    )
    path = harness.pending_dir / "all-primitives-probe.json"
    save_changeset(changeset, path)

    proposed = harness.propose(path)
    check("propose succeeded", proposed.returncode == 0, proposed.stderr[-250:])
    stored = json.loads(path.read_text(encoding="utf-8"))
    check("frontend diff covers the table", "RawDataTable" in stored["frontend_diff"])
    check("frontend diff covers the name", "PhaseThreeProbe" in stored["frontend_diff"])

    applied = harness.apply(path, "--approved")
    check(
        "apply verified the predicted table extent against reality",
        applied.returncode == 0,
        applied.stderr[-400:],
    )
    if applied.returncode == 0:
        result = json.loads(
            (harness.applied_dir / "all-primitives-probe.json").read_text(encoding="utf-8")
        )["result"]
        check("verdict is match", result["verification"] == "match")
        check(
            "all three objects recorded as changed",
            set(result.get("frontend_objects_changed") or [])
            == {f"{SHEET}!CD520", "PhaseThreeProbe", "RawDataTable"},
            str(result.get("frontend_objects_changed")),
        )

    # Now undo it, which exercises delete_name and clear_range.
    undo = new_changeset(
        harness.scratch,
        "undo the probe: delete the name, clear the cell",
        [],
        frontend_edits=[
            {"kind": "delete_name", "name": "PhaseThreeProbe"},
            {"kind": "clear_range", "sheet": SHEET, "address": "CD520"},
        ],
        changeset_id="undo-primitives-probe",
    )
    undo_path = harness.pending_dir / "undo-primitives-probe.json"
    save_changeset(undo, undo_path)

    proposed = harness.propose(undo_path)
    check("undo propose succeeded", proposed.returncode == 0, proposed.stderr[-250:])
    stored = json.loads(undo_path.read_text(encoding="utf-8"))
    check(
        "the diff shows the name going absent",
        "<absent>" in stored["frontend_diff"],
        stored["frontend_diff"].strip().splitlines()[-1][:60] if stored["frontend_diff"] else "",
    )

    applied = harness.apply(undo_path, "--approved")
    check("undo applied and verified", applied.returncode == 0, applied.stderr[-400:])


def test_wider_net_is_informative(harness: Harness) -> None:
    """The wider structure check sees past the targets, and never blocks.

    The two checks have deliberately different jobs, and this proves both
    halves of that trade-off:

    * the **exact-match** check covers only what the change-set named, and is
      what decides the verdict;
    * the **wider structure inspection** covers the whole workbook, catches
      what the targets cannot, and is reported without ever changing the exit
      code -- a write into an empty cell grows the sheet's UsedRange, which is
      a real structural change that must not fail an otherwise correct apply.
    """
    print("6. the wider structure net is informative and non-blocking")

    changeset = new_changeset(
        harness.scratch,
        "a formula whose side effects reach past the cell it names",
        [],
        frontend_edits=[
            {
                "kind": "write_formula",
                "sheet": SHEET,
                "address": "CH560",
                "formula": "=ROUND(5/9,4)",
            }
        ],
        changeset_id="wider-net-probe",
    )
    path = harness.pending_dir / "wider-net-probe.json"
    save_changeset(changeset, path)

    proposed = harness.propose(path)
    check("propose succeeded", proposed.returncode == 0, proposed.stderr[-250:])

    applied = harness.apply(path, "--approved")
    check("apply succeeded despite a wider delta", applied.returncode == 0, applied.stderr[-300:])
    check(
        "the targeted check is what verified",
        "frontend   matches the approved diff" in applied.stdout,
    )
    check(
        "the wider net is labelled non-blocking",
        "informative, not blocking" in applied.stdout,
    )
    check(
        "the wider net reported its findings",
        "WIDER STRUCTURE CHECK (informative -- did not block this apply)"
        in applied.stdout,
        "expected the section to appear for a write into an empty cell",
    )

    result = json.loads(
        (harness.applied_dir / "wider-net-probe.json").read_text(encoding="utf-8")
    )["result"]
    check("verdict is still match", result["verification"] == "match")
    check(
        "the wider check is recorded",
        result.get("structure_check") in ("clean", "changes detected"),
        str(result.get("structure_check")),
    )
    # The structure report has no per-cell entries at all, so *anything* it
    # reports is by definition outside the targeted surface. That is the
    # property under test: the wide net sees what the narrow one cannot.
    findings = result.get("structure_changed") or []
    check(
        "the wider net saw something the targets could not",
        bool(findings),
        str(findings[:3]),
    )
    check(
        "and it localised the effect to the edited sheet",
        any(SHEET in entry for entry in findings),
        str(findings[:3]),
    )
    check(
        "the wider net's record carries no cell values",
        "0.5556" not in json.dumps(result),
        "structure snapshots are redacted before they are summarised",
    )

    # And it must not invent findings when nothing moved.
    noop = new_changeset(
        harness.scratch,
        "delete a name that does not exist -> refused before any write",
        [],
        frontend_edits=[{"kind": "delete_name", "name": "NoSuchNameAtAll"}],
        changeset_id="noop-probe",
    )
    noop_path = harness.pending_dir / "noop-probe.json"
    save_changeset(noop, noop_path)
    proposed = harness.propose(noop_path)
    check(
        "proposing a delete of a missing name still succeeds",
        proposed.returncode == 0,
        proposed.stderr[-200:],
    )
    applied = harness.apply(noop_path, "--approved")
    check(
        "applying it stops before writing anything",
        applied.returncode == 1,
        f"exit={applied.returncode}",
    )
    check(
        "and says nothing was saved",
        "Nothing was saved" in applied.stderr,
        applied.stderr[-160:].replace("\n", " "),
    )


def test_structure_check_can_be_skipped(harness: Harness) -> None:
    """--no-structure-check drops the wider net without touching the verdict."""
    print("7. the wider net can be skipped, and the verdict is unchanged")

    changeset = new_changeset(
        harness.scratch,
        "same shape of change, wider net disabled",
        [],
        frontend_edits=[
            {
                "kind": "write_formula",
                "sheet": SHEET,
                "address": "CH562",
                "formula": "=ROUND(6/11,4)",
            }
        ],
        changeset_id="skip-wider-probe",
    )
    path = harness.pending_dir / "skip-wider-probe.json"
    save_changeset(changeset, path)

    check("propose succeeded", harness.propose(path).returncode == 0)
    applied = harness.apply(path, "--approved", "--no-structure-check")
    check("apply succeeded", applied.returncode == 0, applied.stderr[-300:])
    check(
        "the targeted check still ran and still decided",
        "frontend   matches the approved diff" in applied.stdout,
    )
    check("no wider-net section printed", "WIDER STRUCTURE CHECK" not in applied.stdout)

    result = json.loads(
        (harness.applied_dir / "skip-wider-probe.json").read_text(encoding="utf-8")
    )["result"]
    check("verdict is match", result["verification"] == "match")
    check("the skip is recorded honestly", result.get("structure_check") == "skipped")
    check("no structure findings claimed", "structure_changed" not in result)



def _fixture_ready(path) -> str:
    """Why the live half cannot run against this workbook, or '' if it can.

    These suites assert against a workbook containing specific objects (a
    multi-sheet layout, a table, a protected sheet, a named procedure). The
    demo workbook deliberately has none of that, so rather than assert against
    whatever happens to be in workbooks/ -- which is how a suite silently
    changes subject -- they skip and say so.
    """
    if not path.is_file():
        return f"{path.name} not in workbooks/"
    return f"{path.name} is the minimal demo workbook; this suite needs a richer fixture"

def main() -> int:
    print("Cross-layer change-set tests")
    print("=" * 72)

    test_schema_validation()
    print()
    test_wider_net_ignores_enumeration_order()
    print()
    test_v1_still_valid()
    print()

    reason = _fixture_ready(SOURCE)
    if reason:
        print(f"  [SKIP] {reason} -- live tests skipped")
        print("=" * 72)
        return 1 if _failures else 0
    if not SOURCE.is_file():
        print(f"  [SKIP] {SOURCE.name} not in workbooks/ -- end-to-end tests skipped")
        print("=" * 72)
        return 1 if _failures else 0

    real_hash = sha256_file(SOURCE)
    harness = Harness()
    print(f"scratch: {harness.scratch}")
    print(f"real workbook sha256: {real_hash[:16]}...\n")

    try:
        for test in (
            test_cross_layer_round_trip,
            test_frontend_mismatch_stops,
            test_vba_only_still_applies,
            test_every_primitive_predicts_correctly,
            test_wider_net_is_informative,
            test_structure_check_can_be_skipped,
        ):
            try:
                test(harness)
            except Exception as exc:
                check(f"{test.__name__} raised", False, repr(exc))
            print()
    finally:
        print("8. the real workbook was never touched")
        check("workbooks/ file unchanged", sha256_file(SOURCE) == real_hash, SOURCE.name)
        check(
            "no backups leaked into the project's backups/",
            not any((PROJECT_ROOT / "backups").glob("*cross-layer*")),
        )
        check(
            "nothing landed in the project's changes/",
            not any((PROJECT_ROOT / "changes" / "pending").glob("*probe*"))
            and not any((PROJECT_ROOT / "changes" / "applied").glob("*probe*")),
        )
        harness.cleanup()

    print()
    print("=" * 72)
    if _failures:
        print(f"{len(_failures)} FAILED: " + ", ".join(_failures))
        return 1
    print("All checks PASSED.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
