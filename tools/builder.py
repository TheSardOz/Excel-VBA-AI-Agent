"""Builder primitives: make things that do not exist yet.

Frontend guide Phase 4 (minimal). Two primitives, deliberately narrow:

* :func:`create_workbook` -- a new, empty workbook at a given path and format
* :func:`add_button` -- a form-control button on a sheet, wired to a macro

These are separate from :mod:`tools.frontend_ops` on purpose. Those primitives
*edit* a workbook that already exists and are gated by the frontend-safety
rules; these two *create*, which is a different risk. In particular:

* **Creation never overwrites.** :func:`create_workbook` refuses an existing
  path outright rather than asking Excel to replace it. There is no
  ``--force``: overwriting a workbook is the one mistake no verification can
  undo, and hard rule 7 puts deletion behind a human anyway.
* **The format is asserted, never guessed** (write-safety rule 4). A ``.xlsm``
  is saved as 52 because that is what the extension means; if a caller asks for
  a path whose extension has no known format, this stops.
* **A new workbook is still a workbook.** Once it exists, every other rule
  applies to it as normal -- reads are read-only, writes need a change-set, and
  running its macros needs the macro policy.

``add_button`` is a *frontend* edit in every sense that matters, so it obeys
the same rules as the frontend primitives: it refuses a protected sheet (F8),
and it is reachable from a change-set as the ``add_button`` edit kind rather
than being poked in directly (F1).
"""

from __future__ import annotations

import logging
import os
from pathlib import Path
from typing import Any

from tools.excel_session import expected_file_format, is_supported_workbook
from tools.frontend_ops import (
    FrontendOpsError,
    _clean,
    _require_unprotected,
    calculation_mode,
)
# The guarded COM readers live with the object inspector, which is where the
# quirks they defend against were found.
from tools.inspect_objects import _number, _text

log = logging.getLogger(__name__)

# xlFormControl: the button kind whose OnAction the shape inspector reads.
XL_BUTTON_CONTROL = 0

# A button with no size given. Wide enough for a short caption at 100% zoom.
DEFAULT_BUTTON_WIDTH = 120.0
DEFAULT_BUTTON_HEIGHT = 24.0


class BuilderError(FrontendOpsError):
    """A workbook or object could not be created."""


def create_workbook(path: str | os.PathLike[str], file_format: int | None = None) -> dict[str, Any]:
    """Create a new, empty workbook at ``path``.

    ``file_format`` defaults to the format the extension implies (``.xlsm`` ->
    52, ``.xlsb`` -> 50, ``.xls`` -> 56). Passing one that disagrees with the
    extension is refused: saving a workbook in the wrong format is corruption
    (write-safety rule 4), and a caller who has to state the format twice is
    exactly the caller who will one day state it wrong.

    Needs an open :func:`tools.excel_session.session_scope` or is called inside
    one; it uses that session's Excel rather than starting its own, so hard rule
    3 still holds.

    Returns a summary. Raises :class:`BuilderError` if the path exists, if the
    extension is unsupported, or if Excel refuses to save.
    """
    from tools.excel_session import borrowed_session

    target = Path(path).expanduser().resolve()

    if target.exists():
        raise BuilderError(
            f"{target} already exists. create_workbook never overwrites -- "
            "overwriting a workbook is the one mistake no verification can undo. "
            "Move or delete it yourself first (hard rule 7)."
        )
    if not is_supported_workbook(target):
        raise BuilderError(
            f"{target.name}: unsupported extension {target.suffix!r}. "
            "A workbook this project can carry VBA in is .xlsm, .xlsb or .xls."
        )

    expected = expected_file_format(target)
    if file_format is not None and int(file_format) != expected:
        raise BuilderError(
            f"file_format {file_format} contradicts the extension {target.suffix!r}, "
            f"which means {expected}. Refusing to guess which one you meant "
            "(write-safety rule 4)."
        )

    target.parent.mkdir(parents=True, exist_ok=True)

    with borrowed_session() as session:
        if session.app is None:
            raise BuilderError("no active Excel session")
        log.warning("CREATING WORKBOOK: %s (format %s)", target.name, expected)
        wb = session.app.Workbooks.Add()
        try:
            # Excel's default new workbook carries three sheets on some builds.
            # One is what a builder wants; the rest are noise in every diff.
            while int(wb.Worksheets.Count) > 1:
                wb.Worksheets(int(wb.Worksheets.Count)).Delete()
            wb.SaveAs(str(target), FileFormat=expected)
            created = {
                "path": str(target),
                "name": str(wb.Name),
                "file_format": int(wb.FileFormat),
                "worksheets": [str(ws.Name) for ws in wb.Worksheets],
                "has_vb_project": bool(wb.HasVBProject),
            }
        finally:
            try:
                wb.Close(SaveChanges=False)
            except Exception as exc:
                log.error("closing the new workbook failed: %s", exc)

    if created["file_format"] != expected:
        raise BuilderError(
            f"{target.name} saved as format {created['file_format']}, expected "
            f"{expected}. Refusing to treat that as success."
        )
    return created


def add_button(
    ws,
    name: str,
    position: str,
    caption: str,
    on_action: str,
    *,
    width: float = DEFAULT_BUTTON_WIDTH,
    height: float = DEFAULT_BUTTON_HEIGHT,
) -> dict[str, Any]:
    """Add a form-control button anchored at ``position``, wired to ``on_action``.

    ``position`` is a cell address (``"D2"``); the button is placed at that
    cell's top-left corner. An anchor cell is used rather than raw points
    because points are unreadable in a change-set and drift with column widths
    -- and because a grouped shape's own ``TopLeftCell`` lies (it reports the
    group's), so a cell is what a human can actually check.

    ``on_action`` is the macro name, bare (``"SayHello"``) or module-qualified
    (``"Greeter.SayHello"``). It is **not** verified to exist: a button may be
    wired before the procedure is written, and the change-set that does both is
    the thing that has to be right. The apply's verification catches a wrong
    wiring, and :func:`tools.inspect_objects.list_shapes` reads it back.
    """
    _require_unprotected(ws)

    if not name or not str(name).strip():
        raise BuilderError("a button needs a name; an unnamed shape cannot be found again")
    if not on_action or not str(on_action).strip():
        raise BuilderError(
            f"button {name!r} has no on_action. A button wired to nothing is a "
            "trap, not a control -- give it a macro or do not add it."
        )

    try:
        anchor = ws.Range(position)
        left = float(anchor.Left)
        top = float(anchor.Top)
        anchor_address = _clean(str(anchor.Address))
        del anchor
    except Exception as exc:
        raise BuilderError(f"cannot resolve {position!r} on {ws.Name!r}: {exc}") from exc

    try:
        shape = ws.Shapes.AddFormControl(XL_BUTTON_CONTROL, left, top, float(width), float(height))
    except Exception as exc:
        raise BuilderError(f"could not add a button to {ws.Name!r}: {exc}") from exc

    try:
        shape.Name = str(name)
        shape.OnAction = str(on_action)
        shape.TextFrame.Characters().Text = str(caption)
    except Exception as exc:
        raise BuilderError(f"could not configure button {name!r}: {exc}") from exc

    result = {
        "sheet": ws.Name,
        "name": _text(shape, "Name"),
        "caption": caption,
        "on_action": _text(shape, "OnAction"),
        "anchor": anchor_address,
        "left": _number(shape, "Left"),
        "top": _number(shape, "Top"),
        "width": _number(shape, "Width"),
        "height": _number(shape, "Height"),
        "calculation_mode": calculation_mode(ws.Application),
    }
    del shape
    return result
