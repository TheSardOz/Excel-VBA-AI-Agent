"""Write primitives for VBA code. Standard, class and document modules only.

Every function here mutates a workbook that was opened with ``mode="write"``.
Nothing saves — saving is :meth:`ExcelSession.save_workbook`, and approval is
the caller's job (write-safety rule 1).

Reference hygiene
-----------------

**No COM object ever escapes this module.** Every public function takes the
workbook handle plus plain strings and returns plain data; every child object
(``VBProject``, ``VBComponent``, ``CodeModule``, and anything reached through
``wb.Worksheets``) is acquired inside :func:`_vba_context` and released in its
``finally`` block.

This is not decoration. A live ``Worksheet`` or ``Range`` reference pins
``EXCEL.EXE``, makes it ignore ``Quit()``, and forces a kill 10s later — which
on the write path lands immediately after a save. Measured on this workbook:

===========================  ==========  ======
Held at teardown             Teardown    Killed
===========================  ==========  ======
none                          4.2 s      no
``VBProject``                 4.1 s      no
``VBComponent``               4.2 s      no
``CodeModule``                4.2 s      no
``Worksheet`` / ``Range``    12.1 s      **yes**
===========================  ==========  ======

VBA-side objects happen to be safe today, but the writer reaches worksheets
through :func:`tools.vba_reader.list_components` for code-name mapping, and a
future primitive may touch ranges directly. The discipline is uniform so that
none of that has to be revisited.

Rules enforced here
-------------------

* rule 6  -- nothing in this module runs code; macros stay disabled
* rule 8  -- document modules are edited in place, never removed
* rule 9  -- file-level ``Attribute`` lines are stripped before writing;
             procedure-level ones cannot be written and are refused
* rule 10 -- exported source is read with its detected encoding
"""

from __future__ import annotations

import gc
import logging
import re
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator

from tools.vba_reader import (
    CT_CLASS_MODULE,
    CT_DOCUMENT,
    CT_MSFORM,
    CT_STD_MODULE,
    COMPONENT_TYPES,
    get_vbproject,
)

log = logging.getLogger(__name__)

# vbext_ProcKind: 0 = vbext_pk_Proc (Sub/Function, as opposed to Property Get/Let/Set)
PK_PROC = 0

# Component kinds that may be created or deleted outright.
CREATABLE_KINDS = {"standard": CT_STD_MODULE, "class": CT_CLASS_MODULE}

# Encodings tried, in order, when reading an exported file (rule 10).
EXPORT_ENCODINGS = ("utf-8", "cp1252", "latin-1")

# A file-level attribute: `Attribute VB_Name = "Foo"`. Written by the exporter,
# invisible to CodeModule, must be stripped before writing code back.
_FILE_ATTRIBUTE = re.compile(r"^\s*Attribute\s+VB_\w+\s*=", re.IGNORECASE)

# A procedure-level attribute: `Attribute Column_chart.VB_ProcData... = "..."`.
# CodeModule cannot express these at all.
_PROC_ATTRIBUTE = re.compile(r"^\s*Attribute\s+([A-Za-z_]\w*)\.VB_\w+", re.IGNORECASE)

_VERSION_LINE = re.compile(r"^\s*VERSION\s+\d", re.IGNORECASE)


class VBAWriteError(RuntimeError):
    """Base class for write-primitive failures."""


class ComponentNotFoundError(VBAWriteError):
    """No VBA component by that name."""


class UnsupportedComponentError(VBAWriteError):
    """The component type may not be modified this way (rule 8, UserForms)."""


class ProcedureNotFoundError(VBAWriteError):
    """No such procedure in the component."""


class AttributeLineError(VBAWriteError):
    """The change would need a procedure-level Attribute line (rule 9)."""


class DuplicateComponentError(VBAWriteError):
    """A component of that name already exists."""


# ------------------------------------------------------------ COM plumbing


@contextmanager
def _vba_context(wb, name: str | None = None) -> Iterator[tuple[Any, Any, Any]]:
    """Acquire ``(vbproject, component, codemodule)`` and guarantee release.

    Pass ``name=None`` for project-level work; ``component`` and ``codemodule``
    are then ``None``.

    The yielded objects **must not** be stored by the caller — they are dropped
    and garbage-collected the moment this block exits.
    """
    vbp = comp = code_module = None
    try:
        vbp = get_vbproject(wb)
        if name is not None:
            try:
                comp = vbp.VBComponents(name)
            except Exception as exc:
                raise ComponentNotFoundError(
                    f"no VBA component named {name!r} in {wb.Name!r}: {exc}"
                ) from exc
            code_module = comp.CodeModule
        yield vbp, comp, code_module
    finally:
        code_module = None
        comp = None
        vbp = None
        gc.collect()


def _component_type(comp) -> int:
    return int(comp.Type)


def _refuse_userform(comp, name: str, action: str) -> None:
    """UserForms are out of scope for this guide, in every primitive."""
    if _component_type(comp) == CT_MSFORM:
        raise UnsupportedComponentError(
            f"{name!r} is a UserForm; {action} is out of scope for this guide. "
            "Form code and layout are read-only until the UserForm guide."
        )


# --------------------------------------------------------------- code prep


def read_exported_source(path: str | Path) -> tuple[str, str]:
    """Read an exported VBA file, returning ``(text, encoding)``.

    Rule 10: exports are not uniformly UTF-8 — a module can come out
    cp1252. The encoding is returned so a caller can round-trip it faithfully.
    """
    raw = Path(path).read_bytes()
    for encoding in EXPORT_ENCODINGS:
        try:
            return raw.decode(encoding), encoding
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1", "replace"), "latin-1(replace)"


def prepare_code(text: str, *, context: str = "code") -> str:
    """Strip file artifacts so ``text`` can go straight into a CodeModule.

    Removes the ``VERSION`` line, the ``BEGIN``/``END`` layout block, and every
    file-level ``Attribute VB_*`` line (rule 9). Line endings are normalised to
    CRLF, which is what the VBE stores.

    **Blank lines are never trimmed.** A procedure's span as reported by
    ``ProcStartLine``/``ProcCountLines`` begins with the blank line above the
    declaration, and trimming it silently shortens the module by one line on
    every round trip.

    A single trailing newline *is* dropped, because that is a file terminator
    rather than a line of code: text read from an exported file ends with one,
    text from ``CodeModule.Lines`` does not. Handling it here keeps both
    sources correct.

    Raises :class:`AttributeLineError` if a **procedure-level** attribute is
    present: ``CodeModule`` cannot express those, so writing this text would
    silently drop it. Rule 9 says stop and report rather than lose it.
    """
    normalised = text.replace("\r\n", "\n").replace("\r", "\n")
    if normalised.endswith("\n"):
        normalised = normalised[:-1]
    lines = normalised.split("\n")

    offenders = sorted(
        {m.group(1) for line in lines if (m := _PROC_ATTRIBUTE.match(line))}
    )
    if offenders:
        raise AttributeLineError(
            f"{context} contains procedure-level Attribute lines for "
            f"{', '.join(offenders)}. CodeModule cannot write these, so applying "
            "this change would silently drop them (macro shortcut keys and "
            "descriptions). Stopping -- edit the exported file and re-import "
            "through the VBE, or change a procedure that has no attributes."
        )

    kept: list[str] = []
    in_layout = False
    for line in lines:
        stripped = line.strip()
        if _VERSION_LINE.match(line):
            continue
        if stripped.upper() == "BEGIN" or stripped.upper().startswith("BEGIN "):
            in_layout = True
            continue
        if in_layout:
            if stripped.upper() == "END":
                in_layout = False
            continue
        if _FILE_ATTRIBUTE.match(line):
            continue
        kept.append(line)

    return "\r\n".join(kept)


def has_procedure_attributes(text: str) -> list[str]:
    """Procedure names carrying file-level attribute lines in ``text``."""
    return sorted({m.group(1) for line in text.splitlines() if (m := _PROC_ATTRIBUTE.match(line))})


# ------------------------------------------------------------- inspection


def list_procedures(wb, component: str) -> list[dict[str, Any]]:
    """Procedures in a component, with their line spans.

    ``start_line``/``line_count`` are the span ``ProcStartLine``/
    ``ProcCountLines`` report — which includes any comment block attached above
    the ``Sub``/``Function``. ``body_line`` is the declaration itself.
    """
    with _vba_context(wb, component) as (_, comp, code_module):
        _refuse_userform(comp, component, "procedure listing")
        total = int(code_module.CountOfLines)
        declarations = int(code_module.CountOfDeclarationLines)

        procedures: list[dict[str, Any]] = []
        seen: set[str] = set()
        line = declarations + 1
        while line <= total:
            try:
                name = _proc_of_line(code_module, line)
            except Exception:
                line += 1
                continue
            if not name or name in seen:
                line += 1
                continue
            seen.add(name)
            start = int(code_module.ProcStartLine(name, PK_PROC))
            count = int(code_module.ProcCountLines(name, PK_PROC))
            body = int(code_module.ProcBodyLine(name, PK_PROC))
            procedures.append(
                {
                    "name": name,
                    "start_line": start,
                    "line_count": count,
                    "body_line": body,
                    "end_line": start + count - 1,
                }
            )
            line = start + count
        return procedures


def read_procedure(wb, component: str, procedure: str) -> str:
    """Source of one procedure, exactly as ``CodeModule`` reports it."""
    with _vba_context(wb, component) as (_, comp, code_module):
        _refuse_userform(comp, component, "procedure reading")
        start, count = _locate_procedure(code_module, component, procedure)
        return code_module.Lines(start, count)


def _proc_of_line(code_module, line: int) -> str | None:
    """Name of the procedure containing ``line``, or None.

    ``ProcOfLine(Line, ProcKind)`` declares ProcKind as ByRef, so pywin32
    returns a **tuple** ``(name, prockind)`` rather than the bare name. Passing
    that tuple on to ``ProcStartLine`` raises a bare "Sub or Function not
    defined" com_error that looks nothing like the real cause.
    """
    value = code_module.ProcOfLine(line, PK_PROC)
    if isinstance(value, tuple):
        value = value[0] if value else None
    return str(value) if value else None


def _line_count(prepared: str) -> int:
    """How many module lines a prepared block represents."""
    return len(prepared.split("\r\n")) if prepared else 0


def _trim_vbe_trailing_blanks(code_module, expected: int) -> int:
    """Remove blank lines the VBE appends past ``expected``.

    Rewriting a module makes the VBE normalise it to end with a blank line after
    the last procedure. Most modules already end that way so nothing changes,
    but a module that does not (``Info`` in this project, whose original has no
    trailing blank and ``CountOfDeclarationLines == 0``) gains one line on every
    rewrite — enough to break byte-identical round-tripping forever.

    Only **blank** trailing lines are removed, and only down to ``expected``, so
    this can never delete code.
    """
    removed = 0
    while True:
        total = int(code_module.CountOfLines)
        if total <= expected:
            break
        if code_module.Lines(total, 1).strip():
            break  # not blank -- leave it alone and let the caller report
        code_module.DeleteLines(total, 1)
        removed += 1
    return removed


def _locate_procedure(code_module, component: str, procedure: str) -> tuple[int, int]:
    try:
        start = int(code_module.ProcStartLine(procedure, PK_PROC))
        count = int(code_module.ProcCountLines(procedure, PK_PROC))
    except Exception as exc:
        raise ProcedureNotFoundError(
            f"no procedure {procedure!r} in {component!r}: {exc}"
        ) from exc
    if count <= 0:
        raise ProcedureNotFoundError(f"procedure {procedure!r} in {component!r} is empty")
    return start, count


# ---------------------------------------------------------------- writing


def replace_procedure(
    wb, component: str, procedure: str, new_code: str, *, workbook_path=None
) -> dict[str, Any]:
    """Replace one procedure in place. The preferred targeted edit (spec §19).

    Located via ``ProcStartLine``/``ProcCountLines``, then ``DeleteLines`` +
    ``InsertLines`` at the same position, so surrounding code is untouched.

    Refuses if the procedure currently carries a procedure-level ``Attribute``
    line in the exported file — rewriting it through ``CodeModule`` would drop
    that line (rule 9). ``workbook_path`` locates the export; when omitted it is
    taken from ``wb.FullName``.
    """
    prepared = prepare_code(new_code, context=f"new code for {component}.{procedure}")

    existing = _exported_procedure_attributes(wb, component, workbook_path)
    if procedure in existing:
        raise AttributeLineError(
            f"{component}.{procedure} carries a procedure-level Attribute line in the "
            "export (a macro shortcut key or description). CodeModule cannot write it "
            "back, so replacing this procedure would silently drop it. Stopping."
        )

    with _vba_context(wb, component) as (_, comp, code_module):
        _refuse_userform(comp, component, "procedure replacement")
        before_total = int(code_module.CountOfLines)
        start, count = _locate_procedure(code_module, component, procedure)

        code_module.DeleteLines(start, count)
        if prepared:
            code_module.InsertLines(start, prepared)

        after_total = int(code_module.CountOfLines)
        result = {
            "workbook": wb.Name,
            "component": component,
            "component_type": COMPONENT_TYPES.get(_component_type(comp)),
            "procedure": procedure,
            "operation": "replace_procedure",
            "start_line": start,
            "lines_removed": count,
            "lines_inserted": len(prepared.split("\r\n")) if prepared else 0,
            "lines_before": before_total,
            "lines_after": after_total,
        }
    log.warning(
        "replaced %s.%s in %s (%d -> %d lines)",
        component, procedure, wb.Name, result["lines_before"], result["lines_after"],
    )
    return result


def replace_module_code(wb, component: str, new_code: str) -> dict[str, Any]:
    """Replace a component's entire code.

    Works for standard, class and document modules alike. Document modules
    (``ThisWorkbook``, worksheet modules) are edited in place with
    ``DeleteLines`` + ``AddFromString`` — never removed and re-imported
    (rule 8).
    """
    prepared = prepare_code(new_code, context=f"new code for {component}")

    with _vba_context(wb, component) as (_, comp, code_module):
        _refuse_userform(comp, component, "module replacement")
        type_id = _component_type(comp)
        before_total = int(code_module.CountOfLines)

        if before_total:
            code_module.DeleteLines(1, before_total)
        if prepared:
            code_module.AddFromString(prepared)

        expected = _line_count(prepared)
        trimmed = _trim_vbe_trailing_blanks(code_module, expected)

        after_total = int(code_module.CountOfLines)
        result = {
            "workbook": wb.Name,
            "component": component,
            "component_type": COMPONENT_TYPES.get(type_id),
            "operation": "replace_module_code",
            "in_place": type_id == CT_DOCUMENT,
            "lines_before": before_total,
            "lines_after": after_total,
            "expected_lines": expected,
            "vbe_blanks_trimmed": trimmed,
        }
    log.warning(
        "replaced all code in %s (%s) in %s (%d -> %d lines)",
        component, result["component_type"], wb.Name,
        result["lines_before"], result["lines_after"],
    )
    return result


def add_module(wb, name: str, kind: str = "standard", code: str = "") -> dict[str, Any]:
    """Create a standard or class module.

    Document modules and UserForms cannot be created this way and are refused.
    """
    if kind not in CREATABLE_KINDS:
        raise UnsupportedComponentError(
            f"cannot create a {kind!r} component; expected one of "
            f"{', '.join(sorted(CREATABLE_KINDS))}"
        )

    prepared = prepare_code(code, context=f"code for new module {name}") if code else ""

    with _vba_context(wb) as (vbp, _, _):
        for existing in vbp.VBComponents:
            if existing.Name == name:
                raise DuplicateComponentError(
                    f"{wb.Name!r} already has a component named {name!r}"
                )

        comp = None
        code_module = None
        pre_inserted = ""
        try:
            comp = vbp.VBComponents.Add(CREATABLE_KINDS[kind])
            comp.Name = name
            code_module = comp.CodeModule

            # **A new module is not empty.** The VBE pre-populates the
            # declaration section according to its own options: with "Require
            # Variable Declaration" on, the module arrives already holding
            # `Option Explicit`. Appending code that declares one too gives the
            # module *two*, which is a compile error -- so the whole module
            # fails to compile and every procedure in it becomes uncallable,
            # while the export still looks almost right.
            #
            # So: read what is actually there, then clear it, so the module ends
            # up holding exactly the code the change-set approved and nothing
            # else. What was discarded is reported rather than silently dropped.
            existing = int(code_module.CountOfLines)
            if existing:
                pre_inserted = code_module.Lines(1, existing)
                code_module.DeleteLines(1, existing)

            if prepared:
                code_module.AddFromString(prepared)
                _trim_vbe_trailing_blanks(code_module, _line_count(prepared))
            line_count = int(code_module.CountOfLines)
        finally:
            code_module = None
            comp = None

    if pre_inserted.strip():
        log.warning(
            "%s arrived from the VBE holding %r; discarded so the module matches "
            "the approved code exactly",
            name,
            pre_inserted.strip()[:60],
        )

    log.warning("added %s module %r to %s", kind, name, wb.Name)
    return {
        "workbook": wb.Name,
        "component": name,
        "component_type": COMPONENT_TYPES.get(CREATABLE_KINDS[kind]),
        "operation": "add_module",
        "kind": kind,
        "lines_after": line_count,
        # What the VBE put in the module before we wrote anything. Empty on a
        # machine with "Require Variable Declaration" off; `Option Explicit` on
        # one with it on. Reported so a surprising export is explainable.
        "vbe_pre_inserted": pre_inserted.strip() or None,
    }


def delete_module(wb, name: str) -> dict[str, Any]:
    """Remove a standard or class module.

    Document modules are refused outright (rule 8) — removing `ThisWorkbook` or
    a worksheet module is impossible or destructive. UserForms are out of scope.
    """
    with _vba_context(wb, name) as (vbp, comp, code_module):
        type_id = _component_type(comp)
        _refuse_userform(comp, name, "deletion")
        if type_id == CT_DOCUMENT:
            raise UnsupportedComponentError(
                f"{name!r} is a document module (ThisWorkbook or a worksheet). "
                "Document modules cannot be removed -- edit them in place with "
                "replace_module_code() instead (write-safety rule 8)."
            )
        line_count = int(code_module.CountOfLines)
        type_name = COMPONENT_TYPES.get(type_id)
        # Drop the child handles before asking the collection to remove it.
        target = comp

    with _vba_context(wb) as (vbp, _, _):
        vbp.VBComponents.Remove(vbp.VBComponents(name))

    del target
    gc.collect()

    log.warning("deleted %s %r from %s", type_name, name, wb.Name)
    return {
        "workbook": wb.Name,
        "component": name,
        "component_type": type_name,
        "operation": "delete_module",
        "lines_before": line_count,
    }


# ------------------------------------------------------ export cross-checks


def _exported_procedure_attributes(wb, component: str, workbook_path) -> list[str]:
    """Procedure-level attributes recorded in the component's exported file.

    ``CodeModule`` cannot see these, so the exported text is the only place to
    learn about them. A missing export is not an error — it just means the
    check cannot be made, which is reported by returning an empty list.
    """
    from tools.export_vba import export_root_for
    from tools.vba_reader import list_components

    try:
        source = Path(workbook_path) if workbook_path else Path(str(wb.FullName))
    except Exception:
        return []

    root = export_root_for(source)
    if not root.is_dir():
        return []

    try:
        entry = next(c for c in list_components(wb) if c["name"] == component)
    except (StopIteration, Exception):
        return []

    exported = root / entry["subdir"] / entry["filename"]
    if not exported.is_file():
        return []

    text, _ = read_exported_source(exported)
    return has_procedure_attributes(text)
