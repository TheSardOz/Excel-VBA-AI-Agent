"""End-to-end tests for the propose -> approve -> apply workflow (Phase 3).

    .venv\\Scripts\\python.exe tests\\test_changeset.py

Everything runs against a **scratch copy** in a temp directory, with its own
`vba/` root and its own `changes/applied/`. The real workbook's SHA-256 is
asserted unchanged at the end.

Covered:

  1. change-set validation (malformed sets are refused before anything opens)
  2. propose -- writes nothing, produces a diff, records it
  2b. two edits to one module both survive the prediction (they must chain;
      predicting each from the pristine file kept only the last)
  3. apply WITHOUT --approved -> refuses, workbook untouched (rule 1)
  4. apply WITH --approved -> applies, verifies, lands in applied/ with stamps
  5. a corrupted change-set -> stops at verification, reports, does not record
     as applied (rule 5)
  6. the real workbook was never touched

Exit code 0 if every check passes, 1 otherwise.
"""

from __future__ import annotations

import hashlib
import json
import re
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import tools.apply as apply_cli  # noqa: E402
import tools.propose as propose_cli  # noqa: E402
from tools.changeset import (  # noqa: E402
    ChangeSetError,
    export_snapshot,
    load_changeset,
    new_changeset,
    save_changeset,
    validate_changeset,
)
from tools.excel_session import ExcelSession, is_supported_workbook  # noqa: E402
from tools.export_vba import export_root_for  # noqa: E402
from tools.vba_writer import read_procedure  # noqa: E402

# The built-from-nothing demo workbook. Suites that need a richer fixture
# skip it rather than assert against a workbook that lacks their objects.
DEMO_WORKBOOK = "HelloBuilder.xlsm"

_failures: list[str] = []


def check(label: str, condition: bool, detail: str = "") -> None:
    status = "PASS" if condition else "FAIL"
    print(f"  [{status}] {label}" + (f" -- {detail}" if detail else ""))
    if not condition:
        _failures.append(label)


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _find_workbook() -> Path | None:
    folder = Path(__file__).resolve().parents[1] / "workbooks"
    for p in sorted(folder.glob("*")):
        if p.name == DEMO_WORKBOOK:
            continue  # minimal by design; these suites need a richer fixture
        if p.is_file() and is_supported_workbook(p) and not p.name.startswith("~$"):
            return p
    return None


# --------------------------------------------------------------- pure tests


def test_validation() -> None:
    print("1. change-set validation")
    good = new_changeset(
        "workbooks/X.xlsb",
        "summary",
        [{"kind": "replace_procedure", "component": "M", "procedure": "P", "new_code": "x"}],
    )
    try:
        validate_changeset(good)
        check("well-formed set accepted", True)
    except ChangeSetError as exc:
        check("well-formed set accepted", False, str(exc))

    bad_cases = [
        ("unknown kind", {**good, "edits": [{"kind": "nope", "component": "M"}]}),
        ("no edits", {**good, "edits": []}),
        ("missing component", {**good, "edits": [{"kind": "delete_module"}]}),
        (
            "replace_procedure without procedure",
            {**good, "edits": [{"kind": "replace_procedure", "component": "M", "new_code": "x"}]},
        ),
        (
            "add_module without kind",
            {**good, "edits": [{"kind": "add_module", "component": "M", "new_code": "x"}]},
        ),
        ("bad schema", {**good, "schema": 99}),
        ("unsupported workbook", {**good, "workbook_path": "workbooks/X.xlsx"}),
        ("missing summary", {**good, "summary": ""}),
    ]
    for label, payload in bad_cases:
        try:
            validate_changeset(payload)
            check(f"refuses: {label}", False)
        except ChangeSetError:
            check(f"refuses: {label}", True)


# --------------------------------------------------------------- live tests


class Env:
    def __init__(self, tmp: Path, scratch: Path):
        self.tmp = tmp
        self.scratch = scratch
        self.vba_dir = tmp / "vba"
        self.pending = tmp / "changes" / "pending"
        self.applied = tmp / "changes" / "applied"
        # Keep test backups out of the project's real backups/ directory.
        self.backups = tmp / "backups"
        self.pending.mkdir(parents=True, exist_ok=True)
        self.applied.mkdir(parents=True, exist_ok=True)
        self.backups.mkdir(parents=True, exist_ok=True)

    def propose(self, path: Path) -> int:
        return propose_cli.main([str(self.scratch), str(path), "--vba-dir", str(self.vba_dir)])

    def apply(self, path: Path, approved: bool) -> int:
        argv = [
            str(path),
            "--vba-dir", str(self.vba_dir),
            "--applied-dir", str(self.applied),
            "--backups-dir", str(self.backups),
        ]
        if approved:
            argv.append("--approved")
        return apply_cli.main(argv)


def _make_marker_changeset(env: Env, marker: str) -> Path:
    """A change-set adding one comment line to Utilities.OptimizedMode."""
    with ExcelSession() as session:
        wb = session.open_workbook(env.scratch)
        current = read_procedure(wb, "Utilities", "OptimizedMode")

    lines = current.replace("\r\n", "\n").split("\n")
    at = next(i for i, ln in enumerate(lines) if ln.strip().startswith("Public Sub")) + 1
    new_code = "\n".join(lines[:at] + [marker] + lines[at:])

    changeset = new_changeset(
        env.scratch,
        "Add a marker comment to Utilities.OptimizedMode (round-trip exercise).",
        [
            {
                "kind": "replace_procedure",
                "component": "Utilities",
                "procedure": "OptimizedMode",
                "new_code": new_code,
            }
        ],
        changeset_id="marker-test",
    )
    path = env.pending / "marker-test.json"
    save_changeset(changeset, path)
    return path


def test_propose(env: Env) -> None:
    print("2. propose writes nothing and records a diff")
    before_hash = sha256_file(env.scratch)
    path = _make_marker_changeset(env, "    ' proposed marker")

    code = env.propose(path)
    check("propose exits 0", code == 0, f"exit={code}")
    check("workbook untouched by propose", sha256_file(env.scratch) == before_hash)

    changeset = load_changeset(path)
    diff = changeset.get("diff") or ""
    check("diff recorded", bool(diff.strip()), f"{len(diff)} chars")
    check("diff names the right file", "modules/Utilities.bas" in diff)
    check("diff adds the marker", any(
        ln.startswith("+") and "proposed marker" in ln for ln in diff.splitlines()
    ))
    removed = [ln for ln in diff.splitlines() if ln.startswith("-") and not ln.startswith("---")]
    check("diff removes nothing", removed == [], str(removed))


DECL = re.compile(r"^\s*(?:Public |Private )?(?:Sub|Function) (\w+)", re.M)


def _pick_two_procedures(env: Env) -> tuple[str, list[str]] | None:
    """A standard module in the scratch export holding two attribute-free procedures.

    Modules carrying procedure-level ``Attribute`` lines are skipped --
    ``replace_procedure`` refuses those on purpose (rule 9).
    """
    root = export_root_for(env.scratch, env.vba_dir) / "modules"
    for path in sorted(root.glob("*.bas")):
        text = path.read_text(encoding="utf-8", errors="replace")
        if sum(1 for ln in text.splitlines() if ln.startswith("Attribute ")) > 1:
            continue
        names = DECL.findall(text)
        if len(names) >= 2:
            return path.stem, names[:2]
    return None


def test_propose_chains_edits_in_one_module(env: Env) -> None:
    print("2b. two edits to one module both survive the prediction")
    picked = _pick_two_procedures(env)
    if picked is None:
        check("a module with two attribute-free procedures exists", False)
        return
    component, (first, second) = picked

    markers = {first: "' chain marker one", second: "' chain marker two"}
    edits = []
    with ExcelSession() as session:
        wb = session.open_workbook(env.scratch)
        for proc in (first, second):
            lines = read_procedure(wb, component, proc).replace("\r\n", "\n").split("\n")
            at = next(i for i, ln in enumerate(lines) if DECL.match(ln)) + 1
            edits.append({
                "kind": "replace_procedure",
                "component": component,
                "procedure": proc,
                "new_code": "\n".join(lines[:at] + ["    " + markers[proc]] + lines[at:]),
            })

    path = env.pending / "chain-test.json"
    save_changeset(
        new_changeset(
            env.scratch,
            f"Two edits to {component} in one change-set (prediction chaining).",
            edits,
            changeset_id="chain-test",
        ),
        path,
    )

    before_hash = sha256_file(env.scratch)
    code = env.propose(path)
    check("propose exits 0", code == 0, f"exit={code}")
    check("workbook untouched by propose", sha256_file(env.scratch) == before_hash)

    diff = load_changeset(path).get("diff") or ""
    added = [ln for ln in diff.splitlines() if ln.startswith("+") and not ln.startswith("+++")]
    check("first edit predicted", any("chain marker one" in ln for ln in added),
          f"{component}.{first}")
    check("second edit predicted", any("chain marker two" in ln for ln in added),
          f"{component}.{second}")
    removed = [ln for ln in diff.splitlines() if ln.startswith("-") and not ln.startswith("---")]
    check("diff removes nothing", removed == [], str(removed))


def test_apply_without_approval(env: Env) -> None:
    print("3. apply without --approved refuses (rule 1)")
    before_hash = sha256_file(env.scratch)
    path = env.pending / "marker-test.json"

    code = env.apply(path, approved=False)
    check("refuses with non-zero exit", code == 2, f"exit={code}")
    check("workbook untouched", sha256_file(env.scratch) == before_hash)
    check("change-set still pending", path.is_file())
    check("nothing in applied/", list(env.applied.glob("*.json")) == [])


def test_apply_approved(env: Env) -> None:
    print("4. apply with --approved: applies, verifies, records")
    path = env.pending / "marker-test.json"
    approved_diff = load_changeset(path)["diff"]

    code = env.apply(path, approved=True)
    check("apply exits 0", code == 0, f"exit={code}")
    check("change-set left pending/", not path.is_file())

    applied_files = list(env.applied.glob("*.json"))
    check("change-set landed in applied/", len(applied_files) == 1, str(applied_files))
    if not applied_files:
        return

    record = json.loads(applied_files[0].read_text(encoding="utf-8"))
    result = record.get("result") or {}
    check("verification recorded as match", result.get("verification") == "match",
          str(result.get("verification")))
    check("backup path stamped", bool(result.get("backup")), str(result.get("backup")))
    check(
        "backup went to the test directory, not the project's",
        bool(result.get("backup")) and str(env.backups) in result["backup"],
        str(result.get("backup")),
    )
    check("backup file exists", bool(result.get("backup")) and Path(result["backup"]).is_file())
    check("applied_at stamped", bool(result.get("applied_at")))
    check("files_changed stamped", result.get("files_changed") == ["modules/Utilities.bas"],
          str(result.get("files_changed")))
    check("commit field present and unset", "commit" in result and result["commit"] is None)
    check("approved diff preserved", record.get("diff") == approved_diff)

    # The marker really is in the workbook now.
    with ExcelSession() as session:
        wb = session.open_workbook(env.scratch)
        source = read_procedure(wb, "Utilities", "OptimizedMode")
    check("marker present in the workbook", "proposed marker" in source)


def test_corrupted_changeset_stops(env: Env) -> None:
    """Rule 5: a diff that will not match must stop at verification."""
    print("5. corrupted change-set stops at verification")
    path = _make_marker_changeset(env, "    ' second marker")
    code = env.propose(path)
    check("propose exits 0", code == 0, f"exit={code}")

    # Corrupt the approved diff so the real result cannot match it.
    changeset = load_changeset(path)
    changeset["diff"] = changeset["diff"].replace("second marker", "a completely different line")
    save_changeset(changeset, path)

    applied_before = {p.name for p in env.applied.glob("*.json")}
    workbook_hash_before = sha256_file(env.scratch)

    code = env.apply(path, approved=True)
    check("apply exits non-zero", code == 1, f"exit={code}")
    check("change-set NOT moved to applied/",
          {p.name for p in env.applied.glob("*.json")} == applied_before)
    check("change-set stays in pending/", path.is_file())

    record = json.loads(path.read_text(encoding="utf-8"))
    result = record.get("result") or {}
    check("verification stamped MISMATCH", result.get("verification") == "MISMATCH",
          str(result.get("verification")))
    check("backup recorded for recovery", bool(result.get("backup")))
    check("backup file exists", bool(result.get("backup")) and Path(result["backup"]).is_file())

    # The write did happen -- that is expected; verification is the gate that
    # follows it, and the backup is the way back.
    check("workbook did change (backup is the way back)",
          sha256_file(env.scratch) != workbook_hash_before)
    backup = Path(result["backup"])
    check("backup differs from post-write workbook", sha256_file(backup) != sha256_file(env.scratch))



# These live tests need a workbook containing specific VBA components (several
# attribute-free procedures, a UserForm, a worksheet module). The demo workbook
# is deliberately minimal, so rather than assert against whatever happens to be
# in workbooks/ -- which is how a suite silently changes subject -- they skip.
FIXTURE_NOTE = (
    "needs a fixture workbook with several VBA components; the demo workbook "
    "is minimal by design"
)

def main() -> int:
    print("Change-set workflow tests")
    print("=" * 72)

    try:
        test_validation()
    except Exception as exc:
        check("test_validation raised", False, repr(exc))
    print()

    source = _find_workbook()
    if source is None:
        print("  [SKIP] no workbook in workbooks/ -- live tests skipped")
        print("=" * 72)
        return 1 if _failures else 0

    real_hash = sha256_file(source)

    with tempfile.TemporaryDirectory(prefix="changeset-") as tmpdir:
        tmp = Path(tmpdir)
        scratch = tmp / source.name
        shutil.copy2(source, scratch)
        print(f"scratch copy: {scratch}\n")

        env = Env(tmp, scratch)
        export_snapshot(scratch, env.vba_dir)

        for test in (
            test_propose,
            test_propose_chains_edits_in_one_module,
            test_apply_without_approval,
            test_apply_approved,
            test_corrupted_changeset_stops,
        ):
            try:
                test(env)
            except Exception as exc:
                check(f"{test.__name__} raised", False, repr(exc))
            print()

    print("6. the real workbook was never touched")
    check("workbooks/ file unchanged", sha256_file(source) == real_hash, source.name)
    print()

    print("=" * 72)
    if _failures:
        print(f"{len(_failures)} FAILED: " + ", ".join(_failures))
        return 1
    print("All checks PASSED.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
