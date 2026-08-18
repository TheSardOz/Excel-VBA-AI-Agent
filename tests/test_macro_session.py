"""Tests for the macro-enabled session and the range capture/diff helper.

    .venv\\Scripts\\python.exe tests\\test_macro_session.py

The policy checks (CLAUDE.md "Macro execution policy") are pure -- they refuse
before COM is touched, so they run without Excel and without a workbook:

  1. an empty approved-procedure list is refused at construction (condition 2)
  2. mode="macro" against a path under workbooks/ is refused (condition 1)
  3. mode="macro" without a macro-enabled session is refused (condition 2)
  4. run_macro refuses a procedure not in the approved list (condition 2)
  5. run_macro refuses a network-touching procedure unless approved (condition 5)
  6. a read/write session still force-disables macros (condition 4)

Then the capture/diff helper, which is pure apart from one live capture:

  7. diff_captures: identical, mismatched, tolerance, structural, text-vs-number
  8. capture_path refuses anywhere in the repo except captures/ (rule 10)
  9. live: capture a range read-only and diff it against itself

Exit code 0 if every check passes, 1 otherwise.
"""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.excel_session import (  # noqa: E402
    MACRO,
    MSO_AUTOMATION_SECURITY_FORCE_DISABLE,
    ExcelSession,
    MacroNotPermittedError,
    is_supported_workbook,
)
from tools.range_capture import (  # noqa: E402
    CaptureError,
    capture_path,
    capture_ranges,
    diff_captures,
)

# The built-from-nothing demo workbook. Suites that need a richer fixture
# skip it rather than assert against a workbook that lacks their objects.
DEMO_WORKBOOK = "HelloBuilder.xlsm"

_failures: list[str] = []


def check(label: str, condition: bool, detail: str = "") -> None:
    status = "PASS" if condition else "FAIL"
    print(f"  [{status}] {label}" + (f" -- {detail}" if detail else ""))
    if not condition:
        _failures.append(label)


def expect_refusal(label: str, fn, *, exc=MacroNotPermittedError) -> None:
    """Assert that ``fn`` refuses with ``exc``, and show the message."""
    try:
        fn()
    except exc as caught:
        check(label, True, str(caught).split(".")[0][:70])
    except Exception as other:
        check(label, False, f"wrong exception: {type(other).__name__}: {other}")
    else:
        check(label, False, "no exception raised")


class FakeWorkbook:
    """Stands in for a COM workbook -- run_macro refuses before touching it."""

    Name = "scratch.xlsb"


def _fake_session(**kwargs) -> ExcelSession:
    """A session object that was never entered: enough for the pure checks."""
    return ExcelSession(**kwargs)


# --------------------------------------------------------------- policy


def test_empty_procedure_list() -> None:
    print("1. an empty approved-procedure list is refused (condition 2)")
    expect_refusal(
        "ExcelSession(approved_procedures=[]) refused",
        lambda: ExcelSession(approved_procedures=[]),
    )
    expect_refusal(
        "ExcelSession(approved_procedures=()) refused",
        lambda: ExcelSession(approved_procedures=()),
    )
    session = _fake_session()
    check("approved_procedures=None is an ordinary session", not session.macro_enabled)
    session = _fake_session(approved_procedures=["GroupeTrade"])
    check("a named procedure makes it macro-enabled", session.macro_enabled,
          str(session.approved_procedures))


def test_refuses_workbooks_dir() -> None:
    print("2. mode='macro' refuses a path under workbooks/ (condition 1)")
    root = Path(__file__).resolve().parents[1]
    real = next(
        (p for p in sorted((root / "workbooks").glob("*"))
         if p.name != DEMO_WORKBOOK
         if p.is_file() and is_supported_workbook(p) and not p.name.startswith("~$")),
        None,
    )
    if real is None:
        print(f"  [SKIP] no fixture workbook in workbooks/ ({DEMO_WORKBOOK} is "
              "minimal by design) -- this refusal check needs a real path")
        return

    session = _fake_session(approved_procedures=["GroupeTrade"])
    session.app = object()  # past the "session is not active" guard
    expect_refusal(
        "workbooks/ path refused for mode='macro'",
        lambda: session.open_workbook(real, mode=MACRO),
    )

    # The same file is fine to open read-only -- the refusal is macro-specific.
    from tools.excel_session import _refuse_workbooks_dir

    expect_refusal(
        "_refuse_workbooks_dir refuses any dir named workbooks",
        lambda: _refuse_workbooks_dir(Path("C:/somewhere/else/workbooks/x.xlsb")),
    )
    try:
        _refuse_workbooks_dir(Path(tempfile.gettempdir()) / "scratch.xlsb")
        check("a temp-dir path is permitted", True)
    except MacroNotPermittedError as exc:
        check("a temp-dir path is permitted", False, str(exc))


def test_macro_mode_needs_macro_session() -> None:
    print("3. mode='macro' without an approved list is refused (condition 2)")
    session = _fake_session()
    session.app = object()
    scratch = Path(tempfile.gettempdir()) / "not-really-there.xlsb"
    expect_refusal(
        "mode='macro' on a plain session refused",
        lambda: session.open_workbook(scratch, mode=MACRO),
    )


def test_run_macro_refusals() -> None:
    print("4/5. run_macro refuses unapproved and network procedures")
    session = _fake_session(approved_procedures=["GroupeTrade", "Sum_Volume"])
    wb = FakeWorkbook()

    expect_refusal(
        "unapproved procedure refused",
        lambda: session.run_macro(wb, "Clear_CopyPaste_Data"),
    )
    expect_refusal(
        "unapproved procedure refused even when module-qualified",
        lambda: session.run_macro(wb, "GroupData.Vlookup_Data_BSConvertion"),
    )

    plain = _fake_session()
    expect_refusal(
        "run_macro on a non-macro session refused",
        lambda: plain.run_macro(wb, "GroupeTrade"),
    )

    net = _fake_session(approved_procedures=["Get_Stock_Data"])
    expect_refusal(
        "network procedure refused without separate approval",
        lambda: net.run_macro(wb, "Get_Stock_Data"),
    )
    net_ok = _fake_session(approved_procedures=["Get_Stock_Data"], network_approved=True)
    check("network_approved=True clears the condition-5 gate",
          net_ok.network_approved and "get_stock_data" in
          {a.lower() for a in net_ok.approved_procedures})


def test_default_session_disables_macros() -> None:
    print("6. an ordinary session still force-disables macros (condition 4)")
    session = _fake_session()
    check("macro_enabled is False by default", session.macro_enabled is False)
    check("force-disable constant is 3", MSO_AUTOMATION_SECURITY_FORCE_DISABLE == 3)


# --------------------------------------------------------------- capture


def _capture(values, address="$CH$9:$CH$11", sheet="Data Drop"):
    return {
        "schema": 1, "workbook": "x.xlsb", "workbook_path": "x", "label": "",
        "captured_at": "", "ranges": {sheet: {"CH9:CH11": {
            "address": address, "values": values}}},
    }


def test_diff_captures() -> None:
    print("7. diff_captures")
    same = diff_captures(_capture([[1.0], [2.0], [3.0]]), _capture([[1.0], [2.0], [3.0]]))
    check("identical captures compare equal", same["identical"], f"{same['cells_compared']} cells")
    check("cell count is right", same["cells_compared"] == 3)

    diff = diff_captures(_capture([[1.0], [2.0], [3.0]]), _capture([[1.0], [9.0], [3.0]]))
    check("a changed cell is caught", not diff["identical"] and diff["mismatches"] == 1)
    check("the mismatch names the right cell",
          diff["examples"] and diff["examples"][0]["cell"] == "CH10",
          str(diff["examples"][:1]))

    ulp = diff_captures(_capture([[1.0]]), _capture([[1.0 + 1e-12]]))
    check("exact comparison catches a last-ULP difference", not ulp["identical"])
    tol = diff_captures(_capture([[1.0]]), _capture([[1.0 + 1e-12]]), tolerance=1e-9)
    check("tolerance forgives a last-ULP difference", tol["identical"])

    txt = diff_captures(_capture([["12"]]), _capture([[12.0]]), tolerance=1e-3)
    check("tolerance never equates text with a number", not txt["identical"])

    blank = diff_captures(_capture([[None]]), _capture([[0.0]]))
    check("blank is not zero", not blank["identical"])

    shape = diff_captures(_capture([[1.0], [2.0]]), _capture([[1.0]]))
    check("a shape difference is structural, not silent",
          not shape["identical"] and shape["structural"], str(shape["structural"]))


def test_capture_path_guard() -> None:
    print("8. capture_path keeps captures out of git (rule 10)")
    root = Path(__file__).resolve().parents[1]
    expect_refusal(
        "refuses metadata/ inside the repo",
        lambda: capture_path("x", root / "metadata"),
        exc=CaptureError,
    )
    expect_refusal(
        "refuses the repo root",
        lambda: capture_path("x", root),
        exc=CaptureError,
    )
    good = capture_path("probe", root / "captures")
    check("permits captures/", good.parent.name == "captures", str(good))
    outside = capture_path("probe", Path(tempfile.gettempdir()) / "caps")
    check("permits a path outside the repo", outside.name == "probe.json", str(outside))


def test_live_capture() -> None:
    print("9. live: capture read-only, diff against itself")
    root = Path(__file__).resolve().parents[1]
    source = next(
        (p for p in sorted((root / "workbooks").glob("*"))
         if p.name != DEMO_WORKBOOK
         if p.is_file() and is_supported_workbook(p) and not p.name.startswith("~$")),
        None,
    )
    if source is None:
        print("  [SKIP] no workbook in workbooks/")
        return
    if (source.parent / f"~${source.name}").exists():
        print("  [SKIP] workbook is open in Excel")
        return

    with tempfile.TemporaryDirectory(prefix="capture-") as tmp:
        out = Path(tmp) / "cap.json"
        cap = capture_ranges(source, {"Data Drop": ["F6:H6"]}, out_path=out, label="self")
        check("capture written", out.is_file())
        check("capture has the range", "F6:H6" in cap["ranges"]["Data Drop"])
        report = diff_captures(cap, cap)
        check("a capture equals itself", report["identical"], f"{report['cells_compared']} cells")


def main() -> int:
    print("Macro session + range capture tests")
    print("=" * 72)
    for test in (
        test_empty_procedure_list,
        test_refuses_workbooks_dir,
        test_macro_mode_needs_macro_session,
        test_run_macro_refusals,
        test_default_session_disables_macros,
        test_diff_captures,
        test_capture_path_guard,
        test_live_capture,
    ):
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
