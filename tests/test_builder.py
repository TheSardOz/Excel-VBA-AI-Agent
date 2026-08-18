"""Basic tests for tools/builder.py (frontend guide Phase 4, minimal).

    .venv\\Scripts\\python.exe tests\\test_builder.py

Everything happens in a temp directory. Nothing in `workbooks/` is read,
written or created by this suite.

  1. create_workbook makes a real .xlsm of the right format, with one sheet
  2. it refuses to overwrite, refuses an unsupported extension, and refuses a
     file_format that contradicts the extension
  3. add_button places a button, wires it, and the shape inspector reads the
     OnAction back
  4. add_button refuses an unnamed button, an unwired button, and a protected
     sheet

Exit code 0 if every check passes, 1 otherwise.
"""

from __future__ import annotations

import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.builder import BuilderError, add_button, create_workbook  # noqa: E402
from tools.excel_session import WRITE, borrowed_session, session_scope  # noqa: E402
from tools.frontend_ops import SheetProtectedError  # noqa: E402
from tools.inspect_objects import list_shapes  # noqa: E402

_failures: list[str] = []


def check(label: str, condition: bool, detail: str = "") -> None:
    status = "PASS" if condition else "FAIL"
    print(f"  [{status}] {label}" + (f" -- {detail}" if detail else ""))
    if not condition:
        _failures.append(label)


def test_create_workbook(tmp: Path) -> None:
    print("1. create_workbook")

    target = tmp / "Made.xlsm"
    created = create_workbook(target)
    check("the file exists", target.is_file(), str(target.name))
    check("saved as xlsm (52)", created["file_format"] == 52, str(created["file_format"]))
    check("exactly one worksheet", len(created["worksheets"]) == 1, str(created["worksheets"]))

    print("2. create_workbook refuses the things it should")
    for label, call, expect in (
        ("an existing path", lambda: create_workbook(target), "never overwrites"),
        (
            "an unsupported extension",
            lambda: create_workbook(tmp / "Nope.xlsx"),
            "unsupported extension",
        ),
        (
            "a format that contradicts the extension",
            lambda: create_workbook(tmp / "Other.xlsm", 50),
            "contradicts the extension",
        ),
    ):
        try:
            call()
            check(f"refuses {label}", False, "no exception raised")
        except BuilderError as exc:
            check(f"refuses {label}", expect in str(exc), str(exc)[:60])
        except Exception as exc:
            check(f"refuses {label}", False, repr(exc))

    check("the refused paths were not created", not (tmp / "Other.xlsm").exists())


def test_add_button(tmp: Path) -> None:
    print("3. add_button")

    target = tmp / "Buttons.xlsm"
    create_workbook(target)

    with borrowed_session() as session:
        wb = session.open_workbook(target, mode=WRITE, backups_dir=tmp / "backups")
        ws = wb.Worksheets(1)
        result = add_button(ws, "GoButton", "D2", "Press me", "SayHello")
        check("the button reports its wiring", result["on_action"] == "SayHello", str(result))
        check("anchored where asked", result["anchor"] == "D2", str(result["anchor"]))
        check("it has a size", (result["width"] or 0) > 0 and (result["height"] or 0) > 0)

        print("4. add_button refuses the things it should")
        for label, call, expected in (
            ("an unnamed button", lambda: add_button(ws, "", "D6", "x", "SayHello"), BuilderError),
            ("an unwired button", lambda: add_button(ws, "Dud", "D8", "x", ""), BuilderError),
        ):
            try:
                call()
                check(f"refuses {label}", False, "no exception raised")
            except expected:
                check(f"refuses {label}", True)
            except Exception as exc:
                check(f"refuses {label}", False, repr(exc))

        ws.Protect()
        try:
            add_button(ws, "OnProtected", "D10", "x", "SayHello")
            check("refuses a protected sheet (F8)", False, "no exception raised")
        except SheetProtectedError:
            check("refuses a protected sheet (F8)", True)
        except Exception as exc:
            check("refuses a protected sheet (F8)", False, repr(exc))
        ws.Unprotect()

        ws = None
        session.save_workbook(wb)

    # Reopen and read it back through the Phase 1 inspector.
    with borrowed_session() as session:
        wb = session.open_workbook(target)
        ws = wb.Worksheets(1)
        shapes = list_shapes(ws)
        ws = None

    wired = [s for s in shapes if s.get("on_action")]
    check("exactly one button survived", len(shapes) == 1, f"{len(shapes)} shapes")
    check("the inspector reads its OnAction back", len(wired) == 1, str(wired[:1]))
    if wired:
        button = wired[0]
        check("named as asked", button["name"] == "GoButton", str(button["name"]))
        check(
            "reported as a form control button",
            button["shape_type"] == "form control"
            and (button.get("control") or {}).get("kind") == "button",
            f"{button['shape_type']} / {(button.get('control') or {}).get('kind')}",
        )
        check(
            "the OnAction resolves to the procedure name",
            button["on_action_procedure"] == "SayHello",
            str(button["on_action_procedure"]),
        )
        check("the caption round-trips", button.get("text") == "Press me", str(button.get("text")))


def main() -> int:
    print("Builder primitive tests")
    print("=" * 72)

    tmp = Path(tempfile.mkdtemp(prefix="builder-"))
    (tmp / "backups").mkdir(parents=True, exist_ok=True)
    print(f"scratch: {tmp}\n")

    try:
        with session_scope():
            for test in (test_create_workbook, test_add_button):
                try:
                    test(tmp)
                except Exception as exc:
                    check(f"{test.__name__} raised", False, repr(exc))
                print()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print("=" * 72)
    if _failures:
        print(f"{len(_failures)} FAILED: " + ", ".join(_failures))
        return 1
    print("All checks PASSED.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
