"""Every runnable script in tools/ must actually start.

    .venv\\Scripts\\python.exe tests\\test_entrypoints.py

This exists because of a real regression: `tools/inspect.py` shadows the
stdlib `inspect` module whenever a script in tools/ is run directly (Python
puts the script's own directory first on sys.path, and `dataclasses` imports
`inspect` internally). `tools/check_environment.py` broke the moment
`tools/inspect.py` was added, and nothing caught it because the two were never
run in the same session.

Each entry point is launched in a subprocess exactly the way a user would run
it — `python tools/<name>.py --help` — and must exit 0 without an
ImportError or AttributeError.

Exit code 0 if every check passes, 1 otherwise.
"""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]

ENTRY_POINTS = (
    ("tools/check_environment.py", None),
    ("tools/inspect.py", "--help"),
    ("tools/export.py", "--help"),
)

# Modules that must resolve to the stdlib, not to something in tools/.
SHADOW_RISKS = ("inspect", "json", "logging", "types", "copy", "io")

_failures: list[str] = []


def check(label: str, condition: bool, detail: str = "") -> None:
    status = "PASS" if condition else "FAIL"
    print(f"  [{status}] {label}" + (f" -- {detail}" if detail else ""))
    if not condition:
        _failures.append(label)


def test_entry_points_start() -> None:
    print("1. entry points start without import errors")
    for script, arg in ENTRY_POINTS:
        cmd = [sys.executable, script] + ([arg] if arg else [])
        proc = subprocess.run(
            cmd, cwd=PROJECT_ROOT, capture_output=True, text=True, timeout=300
        )
        combined = proc.stdout + proc.stderr
        broke = any(
            marker in combined
            for marker in ("ImportError", "ModuleNotFoundError", "AttributeError", "Traceback")
        )
        check(
            f"{script} runs",
            proc.returncode == 0 and not broke,
            f"exit={proc.returncode}" + (f" | {combined.strip().splitlines()[-1]}" if broke else ""),
        )


def test_no_stdlib_shadowing() -> None:
    """Report which tools/ filenames collide with stdlib module names.

    `tools/inspect.py` is mandated by the Phase 1 guide (Step 3.2), so the
    collision is deliberate and cannot be asserted away. What the entry-point
    test above guarantees is that it never *bites*: each script repoints
    sys.path[0] at the project root before importing anything.

    This check is informational — it fails only if a NEW collision appears
    that nobody has accounted for.
    """
    print("2. stdlib name collisions in tools/")
    tools_dir = PROJECT_ROOT / "tools"
    known = {"inspect"}  # guide-mandated CLI name; guarded in every entry point

    collisions = {m for m in SHADOW_RISKS if (tools_dir / f"{m}.py").exists()}
    for name in sorted(collisions):
        status = "known, guarded" if name in known else "UNACCOUNTED FOR"
        print(f"  tools/{name}.py shadows stdlib `{name}` -- {status}")

    check(
        "no unaccounted-for stdlib collisions",
        not (collisions - known),
        f"unexpected: {sorted(collisions - known)}" if collisions - known else "only tools/inspect.py",
    )
    check(
        "guard present in every entry point",
        all(
            "sys.path[0] = os.path.dirname(_HERE)" in (PROJECT_ROOT / script).read_text(encoding="utf-8")
            for script, _ in ENTRY_POINTS
        ),
    )


def main() -> int:
    print("Entry point tests")
    print("=" * 72)
    for test in (test_entry_points_start, test_no_stdlib_shadowing):
        try:
            test()
        except Exception as exc:
            check(f"{test.__name__} raised", False, repr(exc))
        print()

    print("=" * 72)
    if _failures:
        print(f"{len(_failures)} FAILED: " + ", ".join(_failures))
        return 1
    print("All checks PASSED.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
