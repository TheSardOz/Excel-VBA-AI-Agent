"""Change-sets: one approved unit of VBA work, as a reviewable JSON file.

A change-set is the artifact that makes write-safety rule 1 ("no silent writes")
a mechanism rather than a promise. It records:

* the target workbook,
* the edits to make,
* a human-readable summary,
* and the **unified diff those edits are predicted to produce** against the
  current export.

That predicted diff is the whole point. ``apply.py`` re-computes the diff from
the real export *after* writing and requires it to match this one exactly
(rule 5). Anything else — a stale change-set, an edit that touched more than
intended, an unexpected VBE normalisation — fails verification loudly instead
of landing quietly.

Layout::

    changes/pending/<id>.json     proposed, not yet applied
    changes/applied/<id>.json     applied, with a result stamp

Both are tracked in Git. Change-sets hold VBA source, never cell values.

**Schema 2 adds the frontend layer** (frontend guide Phase 3). A change-set may
now carry ``frontend_edits`` beside ``edits``, and the two are **one atomic
unit** (F4): propose shows both diffs, apply performs VBA first then frontend
inside a single writable session, and a mismatch on *either* layer is a full
stop with no partial acceptance. Schema 1 change-sets stay valid and keep
working exactly as before -- they are simply ones with no frontend layer.

What the frontend prediction can and cannot cover:

* it covers **formulas as text**, number formats, name targets and table
  extents -- everything an edit determines by itself;
* it does **not** cover formula *results*, because a result needs a
  recalculation that has not happened at propose time (F6 applies at apply
  time instead);
* it therefore captures **no cell values at all**, which is also what hard rule
  10 requires -- change-sets are tracked in Git and the workbook holds real
  business data.
"""

from __future__ import annotations

import datetime as _dt
import difflib
import json
import re
from pathlib import Path
from typing import Any

from tools.excel_session import borrowed_session, is_supported_workbook
from tools.export_vba import export_root_for, export_vba
from tools.vba_writer import (
    _FILE_ATTRIBUTE,
    _VERSION_LINE,
    VBAWriteError,
    prepare_code,
    read_exported_source,
    read_procedure,
)

PROJECT_ROOT = Path(__file__).resolve().parents[1]
CHANGES_DIR = PROJECT_ROOT / "changes"
PENDING_DIR = CHANGES_DIR / "pending"
APPLIED_DIR = CHANGES_DIR / "applied"

SCHEMA_VERSION = 2

# Schema 1 change-sets (VBA-only) remain valid forever: they are read, applied
# and verified exactly as they always were. Only schema 2 may carry a frontend
# layer.
SUPPORTED_SCHEMAS = (1, 2)

EDIT_KINDS = ("replace_procedure", "replace_module_code", "add_module", "delete_module")

# One frontend edit == one call to a tools/frontend_ops primitive.
FRONTEND_EDIT_KINDS = (
    "write_formula",
    "write_name",
    "delete_name",
    "resize_table",
    "clear_range",
    "add_button",
)

# A frontend edit whose footprint is bigger than this cannot be captured
# precisely enough to verify cell by cell (F2), and a change-set that cannot be
# verified is not a change-set. Split it instead of loosening the check.
MAX_SNAPSHOT_CELLS = 500

# Writing a formula can change the cell's number format, and the new format
# is Excel's choice rather than the edit's: `=NOW()` into a General cell
# comes back formatted `d/mm/yyyy h:mm`. That is not predictable from the
# formula text (it depends on the result type, the version and the locale),
# so the format of a cell being written is excluded from the strict match
# and marked with this sentinel on BOTH sides of the comparison. A
# change-set that cares can pin it with `expect: {number_format: ...}`,
# which puts it straight back under the strict match.
UNPREDICTED = "<unpredicted>"

# Text extensions whose diffs are meaningful. .frx is binary by definition.
TEXT_SUFFIXES = (".bas", ".cls", ".frm", ".md")


class ChangeSetError(RuntimeError):
    """The change-set is malformed, stale, or cannot be applied."""


class VerificationError(ChangeSetError):
    """The applied diff did not match the approved diff (rule 5)."""


# ------------------------------------------------------------------- schema


def _timestamp() -> str:
    return _dt.datetime.now().isoformat(timespec="seconds")


def new_changeset(
    workbook_path: str | Path,
    summary: str,
    edits: list[dict[str, Any]] | None = None,
    *,
    frontend_edits: list[dict[str, Any]] | None = None,
    changeset_id: str | None = None,
) -> dict[str, Any]:
    """Build an unvalidated change-set skeleton (no diffs yet).

    Either layer may be empty, but not both. A change-set carrying both is a
    **cross-layer** one and is applied and verified atomically (F4).
    """
    source = Path(workbook_path)
    stamp = _dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    return {
        "schema": SCHEMA_VERSION,
        "id": changeset_id or f"{source.stem}-{stamp}",
        "workbook": source.name,
        "workbook_path": str(workbook_path).replace("\\", "/"),
        "summary": summary,
        "created": _timestamp(),
        "edits": list(edits or []),
        "frontend_edits": list(frontend_edits or []),
        "diff": None,
        "frontend_diff": None,
        "result": None,
    }


def is_cross_layer(changeset: dict[str, Any]) -> bool:
    """True if this change-set touches both VBA and the frontend."""
    return bool(changeset.get("edits")) and bool(changeset.get("frontend_edits"))


def validate_changeset(changeset: dict[str, Any]) -> None:
    """Raise :class:`ChangeSetError` unless the change-set is well-formed."""
    schema = changeset.get("schema")
    if schema not in SUPPORTED_SCHEMAS:
        raise ChangeSetError(
            f"unsupported change-set schema {schema!r}; this tool speaks "
            f"{', '.join(str(s) for s in SUPPORTED_SCHEMAS)}"
        )
    for field in ("id", "workbook", "workbook_path", "summary"):
        if not changeset.get(field):
            raise ChangeSetError(f"change-set is missing required field {field!r}")

    if not is_supported_workbook(changeset["workbook_path"]):
        raise ChangeSetError(
            f"change-set targets an unsupported workbook: {changeset['workbook_path']!r}"
        )

    edits = changeset.get("edits") or []
    frontend_edits = changeset.get("frontend_edits") or []

    if schema == 1:
        # A schema-1 change-set cannot express a frontend layer, so one that
        # carries anyway was hand-edited and must not be silently honoured.
        if frontend_edits:
            raise ChangeSetError(
                "schema 1 change-set carries 'frontend_edits'; that field needs "
                f"schema {SCHEMA_VERSION}. Bump the schema or drop the field."
            )
        if not isinstance(edits, list) or not edits:
            raise ChangeSetError("change-set has no edits")
    else:
        if not isinstance(edits, list) or not isinstance(frontend_edits, list):
            raise ChangeSetError("'edits' and 'frontend_edits' must both be lists")
        if not edits and not frontend_edits:
            raise ChangeSetError("change-set has no edits and no frontend_edits")

    _validate_frontend_edits(frontend_edits)

    # Rule 7: one workbook, one change-set. Enforced structurally -- there is
    # only one workbook field, so this checks the edits do not smuggle another.
    for index, edit in enumerate(edits):
        where = f"edit {index}"
        kind = edit.get("kind")
        if kind not in EDIT_KINDS:
            raise ChangeSetError(
                f"{where}: unknown kind {kind!r}; expected one of {', '.join(EDIT_KINDS)}"
            )
        if not edit.get("component"):
            raise ChangeSetError(f"{where}: missing 'component'")
        if kind == "replace_procedure" and not edit.get("procedure"):
            raise ChangeSetError(f"{where}: replace_procedure needs 'procedure'")
        if kind in ("replace_procedure", "replace_module_code") and edit.get("new_code") is None:
            raise ChangeSetError(f"{where}: {kind} needs 'new_code'")
        if kind == "add_module" and edit.get("module_kind") not in ("standard", "class"):
            raise ChangeSetError(
                f"{where}: add_module needs module_kind 'standard' or 'class'"
            )


# Required fields per frontend edit kind. Each maps one-to-one onto a
# tools/frontend_ops primitive, so a change-set entry *is* the call.
_FRONTEND_REQUIRED = {
    "write_formula": ("sheet", "address", "formula"),
    "write_name": ("name", "refers_to"),
    "delete_name": ("name",),
    "resize_table": ("table", "new_range"),
    "clear_range": ("sheet", "address"),
    "add_button": ("sheet", "name", "position", "caption", "on_action"),
}


def _validate_frontend_edits(frontend_edits: list[dict[str, Any]]) -> None:
    for index, edit in enumerate(frontend_edits):
        where = f"frontend edit {index}"
        if not isinstance(edit, dict):
            raise ChangeSetError(f"{where}: not an object")
        kind = edit.get("kind")
        if kind not in FRONTEND_EDIT_KINDS:
            raise ChangeSetError(
                f"{where}: unknown kind {kind!r}; expected one of "
                f"{', '.join(FRONTEND_EDIT_KINDS)}"
            )
        for field in _FRONTEND_REQUIRED[kind]:
            if not edit.get(field):
                raise ChangeSetError(f"{where}: {kind} needs {field!r}")

        if kind == "write_formula":
            formula = edit["formula"]
            if not isinstance(formula, str) or not formula.startswith("="):
                raise ChangeSetError(
                    f"{where}: formula must start with '=', got {formula!r}. "
                    "A computed value is not a formula (F5), and writing data "
                    "into cells is a different, separately-approved thing (F3)."
                )
            spill = edit.get("spill", "auto")
            if spill not in ("auto", "cse", "never"):
                raise ChangeSetError(
                    f"{where}: spill must be auto, cse or never; got {spill!r}"
                )
        if kind == "write_name" and not str(edit["refers_to"]).startswith("="):
            raise ChangeSetError(
                f"{where}: refers_to must be a formula starting with '=', "
                f"got {edit['refers_to']!r}"
            )


def load_changeset(path: str | Path) -> dict[str, Any]:
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    validate_changeset(data)
    return data


def save_changeset(changeset: dict[str, Any], path: str | Path) -> Path:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(
        json.dumps(changeset, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    return target


# ------------------------------------------------------------ export helpers


def export_snapshot(
    workbook_path: str | Path,
    vba_dir: Path | None = None,
    *,
    incremental: bool = True,
) -> dict[str, bytes]:
    """Export the workbook read-only and return ``{relative path: bytes}``."""
    source = Path(workbook_path)
    with borrowed_session() as session:
        wb = session.open_workbook(source)
        export_vba(wb, source, vba_dir=vba_dir, incremental=incremental)
    return read_export_tree(source, vba_dir)


def read_export_tree(workbook_path: str | Path, vba_dir: Path | None = None) -> dict[str, bytes]:
    """Current bytes of every file in a workbook's export tree."""
    root = export_root_for(workbook_path, vba_dir)
    if not root.is_dir():
        return {}
    return {
        str(p.relative_to(root)).replace("\\", "/"): p.read_bytes()
        for p in sorted(root.rglob("*"))
        if p.is_file()
    }


def split_exported(text: str) -> tuple[str, str]:
    """Split an exported file into ``(header, body)``.

    The header is the leading run of ``VERSION`` / ``BEGIN``…``END`` /
    ``Attribute VB_*`` lines the exporter writes. The body is the code, which is
    what ``CodeModule`` actually holds.

    Procedure-level attributes (``Attribute Foo.VB_ProcData…``) live *inside*
    the body and are deliberately not treated as header.
    """
    normalised = text.replace("\r\n", "\n")
    lines = normalised.split("\n")

    index = 0
    in_layout = False
    while index < len(lines):
        line = lines[index]
        stripped = line.strip()
        if _VERSION_LINE.match(line):
            index += 1
            continue
        if stripped.upper() == "BEGIN" or stripped.upper().startswith("BEGIN "):
            in_layout = True
            index += 1
            continue
        if in_layout:
            if stripped.upper() == "END":
                in_layout = False
            index += 1
            continue
        if _FILE_ATTRIBUTE.match(line):
            index += 1
            continue
        break

    header = "\r\n".join(lines[:index])
    if header:
        header += "\r\n"
    body = "\r\n".join(lines[index:])
    return header, body


def _component_file(workbook_path, component: str, vba_dir, wb=None) -> str | None:
    """Relative export path for a component, e.g. ``modules/Helpers.bas``."""
    root = export_root_for(workbook_path, vba_dir)
    for subdir, suffix in (
        ("modules", ".bas"),
        ("classes", ".cls"),
        ("worksheets", ".cls"),
        ("workbook", ".cls"),
        ("forms", ".frm"),
    ):
        candidate = root / subdir / f"{component}{suffix}"
        if candidate.is_file():
            return f"{subdir}/{component}{suffix}"
    return None


# ----------------------------------------------------------------- diffing


def diff_exports(before: dict[str, bytes], after: dict[str, bytes]) -> str:
    """Unified diff between two export snapshots, deterministic and sorted."""
    chunks: list[str] = []
    for path in sorted(set(before) | set(after)):
        old, new = before.get(path), after.get(path)
        if old == new:
            continue
        if not path.endswith(TEXT_SUFFIXES):
            chunks.append(f"Binary file {path} differs\n")
            continue
        old_text = _decode(old) if old is not None else ""
        new_text = _decode(new) if new is not None else ""
        diff = difflib.unified_diff(
            old_text.splitlines(keepends=True),
            new_text.splitlines(keepends=True),
            fromfile=f"a/{path}" if old is not None else "/dev/null",
            tofile=f"b/{path}" if new is not None else "/dev/null",
            n=3,
        )
        chunk = "".join(diff)
        if chunk:
            if not chunk.endswith("\n"):
                chunk += "\n"
            chunks.append(chunk)
    return "".join(chunks)


def _decode(raw: bytes) -> str:
    for encoding in ("utf-8", "cp1252", "latin-1"):
        try:
            return raw.decode(encoding).replace("\r\n", "\n")
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1", "replace").replace("\r\n", "\n")


def normalise_diff(diff: str) -> str:
    """Compare diffs on content, not on incidental whitespace at the very end."""
    return (diff or "").replace("\r\n", "\n").strip("\n")


# ---------------------------------------------------------------- prediction


def predict_after(
    workbook_path: str | Path,
    before: dict[str, bytes],
    edits: list[dict[str, Any]],
    *,
    vba_dir: Path | None = None,
    wb=None,
) -> dict[str, bytes]:
    """Predict the export tree that applying ``edits`` should produce.

    The prediction is deliberately mechanical: it edits the exported *text* the
    same way the writer will edit the ``CodeModule``. If the real write diverges
    for any reason, verification catches it — that is the safety property, so
    this function never guesses to paper over a difference.

    ``wb`` is an already-open read-only workbook handle, needed to read the
    current text of a procedure.
    """
    after = dict(before)
    encodings: dict[str, str] = {}

    def current_text(path: str) -> str:
        """The file as the edits so far have left it, not as it sits on disk.

        Two edits to the same module have to chain -- the second must see the
        first one's result. Re-reading the file per edit silently kept only the
        last edit to each module, and since ``apply.py`` verifies the real write
        against this prediction, an under-reported prediction turns a correct
        write into a post-write MISMATCH.
        """
        if path not in encodings:
            text, encoding = read_exported_source(
                export_root_for(workbook_path, vba_dir) / path
            )
            encodings[path] = encoding if encoding in ("utf-8", "cp1252") else "utf-8"
            return text
        return after[path].decode(encodings[path])

    for edit in edits:
        kind = edit["kind"]
        component = edit["component"]

        if kind == "delete_module":
            path = _component_file(workbook_path, component, vba_dir)
            if path is None:
                raise ChangeSetError(f"cannot delete {component!r}: not in the export")
            after.pop(path, None)
            encodings.pop(path, None)
            continue

        if kind == "add_module":
            suffix = ".bas" if edit["module_kind"] == "standard" else ".cls"
            subdir = "modules" if edit["module_kind"] == "standard" else "classes"
            path = f"{subdir}/{component}{suffix}"
            if path in after:
                raise ChangeSetError(f"cannot add {component!r}: already exists")
            body = prepare_code(edit.get("new_code") or "")
            header = _new_module_header(component, edit["module_kind"])
            after[path] = (header + body + "\r\n").encode("utf-8")
            encodings[path] = "utf-8"
            continue

        path = _component_file(workbook_path, component, vba_dir)
        if path is None:
            raise ChangeSetError(f"component {component!r} is not in the export tree")
        header, body = split_exported(current_text(path))

        if kind == "replace_module_code":
            new_body = prepare_code(edit["new_code"], context=f"new code for {component}")
        else:
            procedure = edit["procedure"]
            if wb is None:
                raise ChangeSetError(
                    "predicting a procedure replacement needs an open workbook"
                )
            current = read_procedure(wb, component, procedure)
            current_block = current.replace("\r\n", "\n").replace("\r", "\n")
            body_lf = body.replace("\r\n", "\n")
            occurrences = body_lf.count(current_block)
            if occurrences != 1:
                raise ChangeSetError(
                    f"could not locate {component}.{procedure} unambiguously in the "
                    f"export ({occurrences} matches). Re-export and rebuild the "
                    "change-set."
                )
            new_block = prepare_code(
                edit["new_code"], context=f"new code for {component}.{procedure}"
            ).replace("\r\n", "\n")
            new_body = body_lf.replace(current_block, new_block).replace("\n", "\r\n")

        rebuilt = header + new_body
        if not rebuilt.endswith("\r\n"):
            rebuilt += "\r\n"
        after[path] = rebuilt.encode(encodings[path])

    return after


def _new_module_header(component: str, module_kind: str) -> str:
    if module_kind == "standard":
        return f'Attribute VB_Name = "{component}"\r\n'
    return (
        "VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\n"
        f'Attribute VB_Name = "{component}"\r\n'
        "Attribute VB_GlobalNameSpace = False\r\n"
        "Attribute VB_Creatable = False\r\n"
        "Attribute VB_PredeclaredId = False\r\n"
        "Attribute VB_Exposed = False\r\n"
    )


# -------------------------------------------------- frontend: the F2 surface
#
# Frontend verification cannot be a re-export -- a cell change leaves the VBA
# export byte-identical (F2). So the frontend layer gets its own before/after
# pair: a narrow, deterministic snapshot of exactly the objects the edits name,
# rendered to stable text and diffed the same way the VBA layer is.
#
# The snapshot deliberately holds **no cell values**. Two reasons, and either
# alone would be enough: a formula's result needs a recalculation that has not
# happened at propose time (F6), and change-sets are tracked in Git while the
# workbook may hold real business data (hard rule 10).

_A1_RANGE = re.compile(
    r"^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$"
)


def _column_number(letters: str) -> int:
    value = 0
    for char in letters.upper():
        value = value * 26 + (ord(char) - 64)
    return value


def _column_letters(number: int) -> str:
    out = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        out = chr(65 + remainder) + out
    return out


def parse_a1_range(address: str) -> tuple[int, int, int, int]:
    """``'B8:AQ505'`` -> ``(first_col, first_row, last_col, last_row)``."""
    bare = address.split("!")[-1].replace("$", "").strip()
    match = _A1_RANGE.match(bare)
    if not match:
        raise ChangeSetError(f"cannot parse the range {address!r} as A1 notation")
    col1, row1, col2, row2 = match.groups()
    first_col, first_row = _column_number(col1), int(row1)
    last_col = _column_number(col2) if col2 else first_col
    last_row = int(row2) if row2 else first_row
    return first_col, first_row, max(last_col, first_col), max(last_row, first_row)


def expand_addresses(address: str) -> list[str]:
    """Every cell address in a range, row-major. Bounded by MAX_SNAPSHOT_CELLS."""
    first_col, first_row, last_col, last_row = parse_a1_range(address)
    total = (last_col - first_col + 1) * (last_row - first_row + 1)
    if total > MAX_SNAPSHOT_CELLS:
        raise ChangeSetError(
            f"{address} covers {total} cells, over the {MAX_SNAPSHOT_CELLS} that a "
            "change-set can capture precisely. Frontend verification compares cell "
            "by cell (F2), so split this into smaller change-sets rather than "
            "loosening the check."
        )
    return [
        f"{_column_letters(col)}{row}"
        for row in range(first_row, last_row + 1)
        for col in range(first_col, last_col + 1)
    ]


def frontend_targets(frontend_edits: list[dict[str, Any]]) -> dict[str, Any]:
    """What the edits touch: cells per sheet, names, tables."""
    cells: dict[str, list[str]] = {}
    names: list[str] = []
    tables: list[str] = []
    shapes: list[tuple[str, str]] = []

    for edit in frontend_edits:
        kind = edit["kind"]
        if kind in ("write_formula", "clear_range"):
            sheet = edit["sheet"]
            existing = cells.setdefault(sheet, [])
            for addr in expand_addresses(edit["address"]):
                if addr not in existing:
                    existing.append(addr)
        elif kind in ("write_name", "delete_name"):
            if edit["name"] not in names:
                names.append(edit["name"])
        elif kind == "resize_table":
            if edit["table"] not in tables:
                tables.append(edit["table"])
        elif kind == "add_button":
            key = (edit["sheet"], edit["name"])
            if key not in shapes:
                shapes.append(key)

    total_cells = sum(len(v) for v in cells.values())
    if total_cells > MAX_SNAPSHOT_CELLS:
        raise ChangeSetError(
            f"the frontend edits touch {total_cells} cells, over the "
            f"{MAX_SNAPSHOT_CELLS} a change-set can verify cell by cell. Split it."
        )

    return {
        "cells": {sheet: sorted(addrs, key=_cell_sort_key) for sheet, addrs in cells.items()},
        "names": sorted(names),
        "tables": sorted(tables),
        "shapes": sorted(shapes),
    }


def _cell_sort_key(address: str) -> tuple[int, int]:
    col, row, _, _ = parse_a1_range(address)
    return row, col


def frontend_snapshot(wb, targets: dict[str, Any]) -> dict[str, Any]:
    """Read the current state of exactly the objects the edits name. Read-only."""
    from tools.frontend_ops import NamedRangeError, read_cells, read_name, read_table

    snapshot: dict[str, Any] = {"cells": {}, "names": {}, "tables": {}, "shapes": {}}

    for sheet, addresses in targets.get("cells", {}).items():
        try:
            ws = wb.Worksheets(sheet)
        except Exception as exc:
            raise ChangeSetError(f"no worksheet named {sheet!r}: {exc}") from exc
        wanted = set(addresses)
        # One COM read over the bounding block, then keep only the named cells.
        block = _bounding_block(addresses)
        read = read_cells(ws, block, max_cells=MAX_SNAPSHOT_CELLS, include_empty=True)
        for cell in read["cells"]:
            if cell["address"] not in wanted:
                continue
            snapshot["cells"][f"{sheet}!{cell['address']}"] = {
                "formula": cell["formula"],
                "formula2": cell["formula2"],
                "number_format": cell["number_format"],
                "array_kind": cell["array_kind"],
                "spill_range": cell["spill_range"],
            }
        del ws

    for name in targets.get("names", []):
        try:
            found = read_name(wb, name)
        except NamedRangeError:
            snapshot["names"][name] = None  # absent, and that is a state too
            continue
        snapshot["names"][name] = {
            "refers_to": found["refers_to"],
            "scope": found["scope"],
            "visible": found["visible"],
        }

    for sheet, shape_name in targets.get("shapes", []):
        from tools.inspect_objects import list_shapes

        key = f"{sheet}!{shape_name}"
        try:
            ws = wb.Worksheets(sheet)
        except Exception:
            snapshot["shapes"][key] = None
            continue
        # A shape name is not unique in general, but a change-set that adds one
        # is asserting this name is free; two matches means the assertion was
        # wrong, and recording both is what makes that visible at verify time.
        matches = [s for s in list_shapes(ws) if s.get("name") == shape_name]
        del ws
        if not matches:
            snapshot["shapes"][key] = None
            continue
        if len(matches) > 1:
            snapshot["shapes"][key] = {"duplicate_names": len(matches)}
            continue
        found = matches[0]
        snapshot["shapes"][key] = {
            "shape_type": found.get("shape_type"),
            "on_action": found.get("on_action"),
            "anchor": found.get("top_left_cell"),
            "caption": found.get("text"),
        }

    for table in targets.get("tables", []):
        found = read_table(wb, table)
        snapshot["tables"][table] = {
            "sheet": found["sheet"],
            "range": found["range"],
            "header_range": found["header_range"],
            "column_count": found["column_count"],
            "row_count": found["row_count"],
            "show_totals": found["show_totals"],
        }

    return snapshot


def _bounding_block(addresses: list[str]) -> str:
    cols_rows = [parse_a1_range(a) for a in addresses]
    first_col = min(c[0] for c in cols_rows)
    first_row = min(c[1] for c in cols_rows)
    last_col = max(c[2] for c in cols_rows)
    last_row = max(c[3] for c in cols_rows)
    return (
        f"{_column_letters(first_col)}{first_row}:"
        f"{_column_letters(last_col)}{last_row}"
    )


def mask_unpredicted(
    snapshot: dict[str, Any], frontend_edits: list[dict[str, Any]]
) -> dict[str, Any]:
    """Blank the fields a prediction cannot own, on **both** sides of the compare.

    Applied to the before-snapshot, the predicted after, and the real after,
    so the excluded field is identical on every side and produces no diff
    noise -- rather than being quietly tolerated by a loosened comparison.
    Today that is one field: the number format of a cell a formula is
    written into. Everything else stays strict.
    """
    for edit in frontend_edits:
        if edit.get("kind") != "write_formula":
            continue
        if (edit.get("expect") or {}).get("number_format") is not None:
            continue  # pinned by the author: back under the strict match
        sheet = edit["sheet"]
        for addr in expand_addresses(edit["address"]):
            cell = snapshot.get("cells", {}).get(f"{sheet}!{addr}")
            if isinstance(cell, dict):
                cell["number_format"] = UNPREDICTED
    return snapshot


def predict_frontend_after(
    before: dict[str, Any], frontend_edits: list[dict[str, Any]]
) -> dict[str, Any]:
    """Simulate the edits against a snapshot. Mechanical, never clever.

    Deliberate limits, all of which turn into a loud MISMATCH rather than a
    quiet wrong answer:

    * **Results are not predicted** -- nothing here computes a formula.
    * **A multi-cell write predicts the same formula text in every cell.** That
      is exactly right for a structured reference (``[@Column]`` is identical in
      every row, which is what the migration will write) and wrong for a
      relative A1 reference, which Excel adjusts per row. The wrong case fails
      verification instead of landing.
    * **A spill is not predicted.** Whether ``=SEQUENCE(3)`` spills depends on
      its result, so the default prediction is an ordinary formula. A change-set
      that *intends* a spill says so in an ``expect`` block, and one that spills
      unintentionally stops at verification.
    """
    import copy

    after = copy.deepcopy(before)

    for edit in frontend_edits:
        kind = edit["kind"]

        if kind == "write_formula":
            sheet, formula = edit["sheet"], edit["formula"]
            spill = edit.get("spill", "auto")
            expect = edit.get("expect") or {}
            array_kind = expect.get(
                "array_kind", "CSE array" if spill == "cse" else None
            )
            for addr in expand_addresses(edit["address"]):
                key = f"{sheet}!{addr}"
                cell = after["cells"].setdefault(key, {})
                cell["formula"] = formula
                cell["formula2"] = expect.get("formula2", formula)
                cell["number_format"] = expect.get("number_format", UNPREDICTED)
                cell["array_kind"] = array_kind
                cell["spill_range"] = expect.get("spill_range")

        elif kind == "clear_range":
            sheet = edit["sheet"]
            for addr in expand_addresses(edit["address"]):
                key = f"{sheet}!{addr}"
                cell = after["cells"].setdefault(key, {})
                cell["formula"] = None
                cell["formula2"] = None
                cell["array_kind"] = None
                cell["spill_range"] = None
                # ClearContents keeps formats; Clear() would not, which is why
                # clear_range only ever clears contents.
                cell["number_format"] = cell.get("number_format")

        elif kind == "write_name":
            scope = edit.get("scope")
            after["names"][edit["name"]] = {
                "refers_to": edit["refers_to"],
                "scope": "worksheet" if scope else "workbook",
                "visible": edit.get("visible", True),
            }

        elif kind == "delete_name":
            after["names"][edit["name"]] = None

        elif kind == "add_button":
            after.setdefault("shapes", {})[f"{edit['sheet']}!{edit['name']}"] = {
                "shape_type": "form control",
                "on_action": edit["on_action"],
                "anchor": edit["position"].replace("$", ""),
                "caption": edit["caption"],
            }

        elif kind == "resize_table":
            table = after["tables"].get(edit["table"])
            if table is None:
                raise ChangeSetError(
                    f"cannot predict a resize of {edit['table']!r}: it is not in the "
                    "before-snapshot"
                )
            first_col, first_row, last_col, last_row = parse_a1_range(edit["new_range"])
            body_rows = last_row - first_row  # minus the header row
            if table.get("show_totals"):
                body_rows -= 1
            table["range"] = (
                f"{_column_letters(first_col)}{first_row}:"
                f"{_column_letters(last_col)}{last_row}"
            )
            table["header_range"] = (
                f"{_column_letters(first_col)}{first_row}:"
                f"{_column_letters(last_col)}{first_row}"
            )
            table["column_count"] = last_col - first_col + 1
            table["row_count"] = max(body_rows, 0)

    return after


def render_frontend(snapshot: dict[str, Any]) -> str:
    """A stable text rendering, so the frontend layer diffs like the VBA one."""
    lines: list[str] = []

    cells = snapshot.get("cells", {})
    if cells:
        lines.append("# cells")
        for key in sorted(cells, key=_cell_key_sort):
            state = cells[key] or {}
            lines.append(
                f"{key}  formula={state.get('formula')!r}"
                f"  formula2={state.get('formula2')!r}"
                f"  format={state.get('number_format')!r}"
                f"  array={state.get('array_kind')!r}"
                f"  spill={state.get('spill_range')!r}"
            )

    names = snapshot.get("names", {})
    if names:
        lines.append("# names")
        for key in sorted(names):
            state = names[key]
            if state is None:
                lines.append(f"{key}  <absent>")
            else:
                lines.append(
                    f"{key}  scope={state.get('scope')!r}"
                    f"  refers_to={state.get('refers_to')!r}"
                    f"  visible={state.get('visible')!r}"
                )

    shapes = snapshot.get("shapes", {})
    if shapes:
        lines.append("# shapes")
        for key in sorted(shapes):
            state = shapes[key]
            if state is None:
                lines.append(f"{key}  <absent>")
            else:
                lines.append(
                    f"{key}  type={state.get('shape_type')!r}"
                    f"  on_action={state.get('on_action')!r}"
                    f"  anchor={state.get('anchor')!r}"
                    f"  caption={state.get('caption')!r}"
                )

    tables = snapshot.get("tables", {})
    if tables:
        lines.append("# tables")
        for key in sorted(tables):
            state = tables[key] or {}
            lines.append(
                f"{key}  sheet={state.get('sheet')!r}  range={state.get('range')!r}"
                f"  header={state.get('header_range')!r}"
                f"  cols={state.get('column_count')!r}"
                f"  rows={state.get('row_count')!r}"
                f"  totals={state.get('show_totals')!r}"
            )

    return "\n".join(lines) + ("\n" if lines else "")


def _cell_key_sort(key: str) -> tuple[str, int, int]:
    sheet, _, addr = key.rpartition("!")
    row, col = _cell_sort_key(addr)
    return sheet, row, col


def diff_frontend(before: dict[str, Any], after: dict[str, Any]) -> str:
    """Unified diff between two frontend snapshots."""
    old = render_frontend(before).splitlines(keepends=True)
    new = render_frontend(after).splitlines(keepends=True)
    chunk = "".join(
        difflib.unified_diff(old, new, fromfile="a/frontend", tofile="b/frontend", n=3)
    )
    if chunk and not chunk.endswith("\n"):
        chunk += "\n"
    return chunk


# ---------------------------------------------- the wider, informative net
#
# The targeted snapshot above is the *blocking* check: it compares exactly the
# objects the edits name, and a difference there stops the apply. Its blind
# spot is everything the edits did **not** name -- a spill landing in a
# neighbour, a resize shifting what sits below, a name whose deletion breaks a
# formula three sheets away.
#
# So a second, wider check runs after the apply: a full structure inspection,
# before and after, diffed. It is **informative and never blocks**, because it
# is too broad to be an approval surface -- it moves for reasons that have
# nothing to do with the change-set (a UsedRange growing, a pivot's extent
# shifting), and blocking on it would train people to ignore it. Its job is to
# make a side effect *visible* in the apply report and in the stamp, so a human
# can judge it, not to decide anything on its own.


def structure_snapshot(wb) -> dict[str, Any]:
    """A full, **redacted** structure report -- the wider net's before/after.

    Redacted on the way in, not on the way out: this ends up summarised in a
    change-set, and change-sets are tracked in Git (hard rule 10).
    """
    from tools.inspect_workbook import inspect_workbook, redact_values

    return redact_values(inspect_workbook(wb, formula_samples=True, objects=True))


# Sections of the structure report whose *order* carries no meaning, and the
# key that identifies an entry within them. Comparing these by list index made
# the wider net report a pivot as "changed" when the only thing that moved was
# its position in the enumeration -- noise, in a signal whose whole value is
# that a human reads it. Field order *inside* a pivot (rows, columns, data) is
# meaningful and is left alone.
_STABLE_KEYS: dict[str, tuple[str, ...]] = {
    "worksheets": ("name",),
    "named_ranges": ("name", "scope_name"),
    "tables": ("sheet", "name"),
    "pivot_tables": ("sheet", "name"),
    "slicer_caches": ("name",),
    "charts": ("sheet", "name", "kind"),
    "shapes": ("container", "name", "index"),
}


def normalise_structure(snapshot: dict[str, Any]) -> dict[str, Any]:
    """Sort the order-insensitive sections so a comparison sees content, not order."""
    import copy

    clean = copy.deepcopy(snapshot)

    def sort_key(entry: Any, keys: tuple[str, ...]) -> tuple:
        if not isinstance(entry, dict):
            return (str(entry),)
        return tuple(str(entry.get(k)) for k in keys)

    def walk(node: Any) -> None:
        if isinstance(node, dict):
            for key, value in node.items():
                if key in _STABLE_KEYS and isinstance(value, list):
                    value.sort(key=lambda e: sort_key(e, _STABLE_KEYS[key]))
                walk(value)
        elif isinstance(node, list):
            for item in node:
                walk(item)

    walk(clean)
    return clean


def structure_changed_paths(
    before: dict[str, Any], after: dict[str, Any], *, limit: int = 200
) -> list[str]:
    """Dotted paths that differ between two structure snapshots.

    Compact by design -- this goes into the result stamp, where a full diff
    would be unreadable and enormous. The full diff is printed instead.
    """
    changed: list[str] = []

    def walk(old: Any, new: Any, path: str) -> None:
        if len(changed) >= limit:
            return
        if isinstance(old, dict) and isinstance(new, dict):
            for key in sorted(set(old) | set(new)):
                if key not in old:
                    changed.append(f"{path}.{key} <added>")
                elif key not in new:
                    changed.append(f"{path}.{key} <removed>")
                else:
                    walk(old[key], new[key], f"{path}.{key}")
        elif isinstance(old, list) and isinstance(new, list):
            if len(old) != len(new):
                changed.append(f"{path} <count {len(old)} -> {len(new)}>")
            for index, (a, b) in enumerate(zip(old, new)):
                walk(a, b, f"{path}[{index}]")
        elif old != new:
            changed.append(f"{path}: {old!r} -> {new!r}")

    walk(normalise_structure(before), normalise_structure(after), "")
    return [c.lstrip(".") for c in changed[:limit]]


def diff_structure(before: dict[str, Any], after: dict[str, Any]) -> str:
    """Unified diff of two structure snapshots, rendered as sorted JSON."""
    old = json.dumps(
        normalise_structure(before), indent=2, sort_keys=True, ensure_ascii=False
    ).splitlines(keepends=True)
    new = json.dumps(
        normalise_structure(after), indent=2, sort_keys=True, ensure_ascii=False
    ).splitlines(keepends=True)
    chunk = "".join(
        difflib.unified_diff(old, new, fromfile="a/structure", tofile="b/structure", n=2)
    )
    if chunk and not chunk.endswith("\n"):
        chunk += "\n"
    return chunk


def build_frontend_diff(changeset: dict[str, Any], wb) -> str:
    """Predicted frontend diff for an open, read-only workbook handle."""
    frontend_edits = changeset.get("frontend_edits") or []
    if not frontend_edits:
        return ""
    targets = frontend_targets(frontend_edits)
    before = mask_unpredicted(frontend_snapshot(wb, targets), frontend_edits)
    after = predict_frontend_after(before, frontend_edits)
    return diff_frontend(before, after)


def summarise_frontend_edits(changeset: dict[str, Any]) -> list[str]:
    """One human-readable line per frontend edit."""
    lines = []
    for edit in changeset.get("frontend_edits") or []:
        kind = edit["kind"]
        if kind == "write_formula":
            spill = edit.get("spill", "auto")
            lines.append(
                f"write formula {edit['sheet']}!{edit['address']} = {edit['formula']}"
                + (f"  [spill={spill}]" if spill != "auto" else "")
            )
        elif kind == "clear_range":
            flag = "  [allow_large]" if edit.get("allow_large") else ""
            lines.append(f"clear contents {edit['sheet']}!{edit['address']}{flag}")
        elif kind == "write_name":
            scope = edit.get("scope")
            where = f" scoped to {scope!r}" if scope else " (workbook-scoped)"
            lines.append(f"write name {edit['name']} -> {edit['refers_to']}{where}")
        elif kind == "delete_name":
            lines.append(f"delete name {edit['name']}")
        elif kind == "add_button":
            lines.append(
                f"add button {edit['sheet']}!{edit['name']} at {edit['position']} "
                f"captioned {edit['caption']!r} -> {edit['on_action']}"
            )
        else:
            flag = "  [allow_shrink]" if edit.get("allow_shrink") else ""
            lines.append(f"resize table {edit['table']} -> {edit['new_range']}{flag}")
    return lines


def build_diffs(
    changeset: dict[str, Any], *, vba_dir: Path | None = None, refresh_export: bool = True
) -> tuple[str, str]:
    """Both predicted diffs, ``(vba, frontend)``. Read-only; writes nothing.

    A frontend-only change-set still gets its VBA diff computed, and it must
    come back empty: proving the VBA layer did *not* move is part of verifying a
    frontend change (F4), not an optional extra.
    """
    validate_changeset(changeset)
    workbook_path = Path(changeset["workbook_path"])
    if not workbook_path.is_file():
        raise ChangeSetError(f"workbook not found: {workbook_path}")

    if refresh_export:
        before = export_snapshot(workbook_path, vba_dir)
    else:
        before = read_export_tree(workbook_path, vba_dir)
    if not before:
        raise ChangeSetError(
            f"no export tree for {workbook_path.name}; run tools/export.py first"
        )

    with borrowed_session() as session:
        wb = session.open_workbook(workbook_path)
        try:
            after = predict_after(
                workbook_path, before, changeset.get("edits") or [], vba_dir=vba_dir, wb=wb
            )
        except VBAWriteError as exc:
            raise ChangeSetError(str(exc)) from exc
        frontend = build_frontend_diff(changeset, wb)

    return diff_exports(before, after), frontend


def build_diff(
    changeset: dict[str, Any], *, vba_dir: Path | None = None, refresh_export: bool = True
) -> str:
    """The VBA diff alone. Kept for schema-1 callers; prefer :func:`build_diffs`."""
    vba, _ = build_diffs(changeset, vba_dir=vba_dir, refresh_export=refresh_export)
    return vba


def summarise_edits(changeset: dict[str, Any]) -> list[str]:
    """One human-readable line per VBA edit."""
    lines = []
    for edit in changeset.get("edits") or []:
        kind = edit["kind"]
        component = edit["component"]
        if kind == "replace_procedure":
            lines.append(f"replace procedure {component}.{edit['procedure']}")
        elif kind == "replace_module_code":
            lines.append(f"replace all code in {component}")
        elif kind == "add_module":
            lines.append(f"add {edit['module_kind']} module {component}")
        else:
            lines.append(f"delete module {component}")
    return lines


def stamp_result(
    changeset: dict[str, Any],
    *,
    backup: str | None,
    verification: str,
    files_changed: list[str],
    commit: str | None = None,
    verification_vba: str | None = None,
    verification_frontend: str | None = None,
    frontend_objects_changed: list[str] | None = None,
    structure_check: str | None = None,
    structure_changed: list[str] | None = None,
    export_gate: str | None = None,
) -> dict[str, Any]:
    """Record what the apply produced.

    ``verification`` keeps its schema-1 meaning -- the overall verdict, and the
    one the session-start MISMATCH check reads. The per-layer verdicts are
    additive, so a cross-layer failure says *which* layer moved without changing
    what an older reader sees.

    ``structure_check`` / ``structure_changed`` record the **wider net**, which
    is informative only. A populated ``structure_changed`` on an otherwise
    matching apply is not a failure -- it is a list of things a human should
    glance at.
    """
    result: dict[str, Any] = {
        "applied_at": _timestamp(),
        "backup": backup,
        "verification": verification,
        "files_changed": files_changed,
        "commit": commit,
    }
    if verification_vba is not None:
        result["verification_vba"] = verification_vba
    if verification_frontend is not None:
        result["verification_frontend"] = verification_frontend
    if frontend_objects_changed is not None:
        result["frontend_objects_changed"] = frontend_objects_changed
    if export_gate is not None:
        result["export_gate"] = export_gate
    if structure_check is not None:
        result["structure_check"] = structure_check
    if structure_changed:
        result["structure_changed"] = structure_changed
    changeset["result"] = result
    return changeset
