"""Export a workbook's VBA project to Git-friendly text files.

Layout is namespaced per workbook (CLAUDE.md "Workflow rules"), superseding the
flat tree in the Phase 1 guide and spec §13::

    vba/<WorkbookName>/modules/*.bas
    vba/<WorkbookName>/classes/*.cls
    vba/<WorkbookName>/forms/*.frm  + *.frx + *.manifest.md
    vba/<WorkbookName>/worksheets/*.cls
    vba/<WorkbookName>/workbook/ThisWorkbook.cls

Read-only with respect to the workbook: ``VBComponent.Export`` writes files to
disk and does not modify the project.

Constraint 7: exported files keep their hidden ``Attribute VB_...`` lines. They
are needed for a later round trip, so nothing here rewrites or reformats the
exported bytes.
"""

from __future__ import annotations

import hashlib
import logging
import os
import re
import shutil
import tempfile
from pathlib import Path
from typing import Any

# A procedure-level attribute line: present in an exported file, invisible
# to CodeModule. Mirrors vba_writer._PROC_ATTRIBUTE.
_PROC_ATTRIBUTE = re.compile(r"^\s*Attribute\s+([A-Za-z_]\w*)\.VB_")

from tools.vba_reader import (
    CT_DOCUMENT,
    CT_MSFORM,
    describe_controls,
    get_vbproject,
    list_components,
)

log = logging.getLogger(__name__)

PROJECT_ROOT = Path(__file__).resolve().parents[1]
VBA_DIR = PROJECT_ROOT / "vba"

SUBDIRS = ("modules", "classes", "forms", "worksheets", "workbook")


def export_root_for(workbook_path: str | os.PathLike[str], vba_dir: Path | None = None) -> Path:
    """``vba/<WorkbookName>/`` for this workbook (name without extension)."""
    stem = Path(workbook_path).stem
    return (vba_dir or VBA_DIR) / stem


def _write_text(path: Path, text: str) -> None:
    """Write VBA source with CRLF, matching what the VBE itself emits."""
    path.write_text(text, encoding="utf-8", newline="\r\n")


def _code_fingerprint(text: str, *, from_file: bool = False) -> tuple[int, str]:
    """``(line count, sha256)`` of module code, normalised for file-vs-VBE comparison.

    Only two things are normalised, and both are artefacts rather than content:

    * **exactly one** trailing newline on text that came from a file --
      ``CodeModule.Lines()`` ends at the last character, an exported file ends
      with a terminator. One, not a run: see the warning below.
    * **procedure-level** attributes (``Attribute Foo.VB_ProcData...``), which
      exist only in the file -- ``CodeModule`` cannot see them at all, so
      without this, any module carrying one would read as changed on every export.

    File-level ``Attribute VB_*`` lines are not handled here; the caller strips
    the header with ``split_exported`` before calling.

    **Trailing blank lines are content, not noise.** An earlier version trimmed
    every trailing blank from both sides, which made the gate blind to exactly
    the `Info` erosion this project already knows about: the VBE drops one
    trailing blank per rewrite, and a fingerprint that ignored them reported the
    module as unchanged, skipped the export, and hid a real difference from
    verification. A gate that quietly narrows what a diff can see is worse than
    no gate, so the only trailing newline removed is the file terminator.
    """
    normalised = text.replace("\r\n", "\n").replace("\r", "\n")
    if from_file and normalised.endswith("\n"):
        normalised = normalised[:-1]
    lines = [ln for ln in normalised.split("\n") if not _PROC_ATTRIBUTE.match(ln)]
    body = "\n".join(lines)
    return len(lines), hashlib.sha256(body.encode("utf-8", "replace")).hexdigest()


def _is_unchanged(comp, target: Path) -> bool:
    """True if the exported file already holds exactly this component's code.

    The gate that makes an export incremental. It is deliberately a *content*
    comparison rather than a timestamp or a cached manifest: nothing can go
    stale, and if the comparison cannot be made for any reason the answer is
    "changed", so the component is re-exported. A wrong "unchanged" would let a
    real edit escape the diff that verification depends on, so every uncertain
    path falls the safe way.
    """
    if not target.is_file():
        return False
    try:
        code_module = comp.CodeModule
        count = int(code_module.CountOfLines)
        current = code_module.Lines(1, count) if count else ""
        del code_module
    except Exception:
        return False

    try:
        from tools.vba_writer import read_exported_source

        text, _ = read_exported_source(target)
    except Exception:
        return False

    # Strip the exporter's header; what remains is what CodeModule holds.
    from tools.changeset import split_exported

    try:
        _, body = split_exported(text)
    except Exception:
        return False

    return _code_fingerprint(body, from_file=True) == _code_fingerprint(current)


def export_vba(
    wb,
    workbook_path: str | os.PathLike[str],
    *,
    vba_dir: Path | None = None,
    clean: bool = True,
    incremental: bool = True,
) -> dict[str, Any]:
    """Export every VBA component of ``wb`` as text.

    ``clean`` removes files under the workbook's export root that are no longer
    in the project, so a deleted module disappears from the diff instead of
    lingering. Only the five known subdirectories are touched.

    ``incremental`` (default) skips re-exporting a component whose exported file
    already holds exactly its current code, compared by line count and content
    hash. Forms are always exported -- their ``.frx`` sidecar and manifest have
    their own preservation logic and are not worth second-guessing for speed.
    Pass ``incremental=False`` for an unconditional export; ``apply.py`` does
    that after a MISMATCH, where nothing may be taken on trust.
    """
    vbp = get_vbproject(wb)  # gate: protection / trust centre
    components = list_components(wb)

    root = export_root_for(workbook_path, vba_dir)
    for sub in SUBDIRS:
        (root / sub).mkdir(parents=True, exist_ok=True)

    written: list[str] = []
    failed: list[dict[str, str]] = []
    manifests: list[str] = []
    skipped: list[dict[str, str]] = []
    frx_preserved: list[str] = []
    unchanged: list[str] = []

    for entry in components:
        name = entry["name"]
        target_dir = root / entry["subdir"]
        target = target_dir / entry["filename"]

        try:
            comp = vbp.VBComponents(name)
        except Exception as exc:
            failed.append({"component": name, "error": f"not retrievable: {exc}"})
            continue

        if entry["type_id"] == CT_MSFORM:
            try:
                preserved = _export_form(comp, entry, target_dir, target)
                written.append(str(target.relative_to(root)))
                manifests.append(str((target_dir / f"{name}.manifest.md").relative_to(root)))
                if preserved:
                    frx_preserved.append(f"{name}.frx")
            except Exception as exc:
                failed.append({"component": name, "error": f"form export failed: {exc}"})
            continue

        if incremental and _is_unchanged(comp, target):
            unchanged.append(str(target.relative_to(root)))
            written.append(str(target.relative_to(root)))
            continue

        # An empty document module exports as a stub with attributes only.
        # Keep it: its existence is part of the project structure.
        try:
            comp.Export(str(target))
            written.append(str(target.relative_to(root)))
        except Exception as exc:
            # Fall back to writing the code module text directly. This is the
            # documented path for document modules (constraint 6) and the
            # safety net for anything Export refuses.
            log.warning("Export failed for %r (%s); writing CodeModule text", name, exc)
            try:
                code_module = comp.CodeModule
                count = int(code_module.CountOfLines)
                text = code_module.Lines(1, count) if count else ""
                header = f'Attribute VB_Name = "{name}"\r\n'
                _write_text(target, header + text)
                written.append(str(target.relative_to(root)))
                skipped.append(
                    {
                        "component": name,
                        "note": f"VBIDE Export unavailable ({exc}); "
                        "wrote CodeModule text instead",
                    }
                )
            except Exception as inner:
                failed.append({"component": name, "error": f"{exc} / fallback: {inner}"})
                continue

    # .frx sidecars appear next to the .frm automatically; record them.
    sidecars = sorted(p.name for p in (root / "forms").glob("*.frx"))

    if clean:
        removed = _remove_stale(root, components, manifests)
    else:
        removed = []

    document_map = [
        {
            "component": c["name"],
            "kind": c.get("document_kind"),
            "sheet_name": c.get("sheet_name"),
        }
        for c in components
        if c["type_id"] == CT_DOCUMENT
    ]

    return {
        "workbook": wb.Name,
        "project_name": vbp.Name,
        "export_root": str(root),
        "component_count": len(components),
        "files_written": sorted(written),
        "manifests": sorted(manifests),
        "frx_sidecars": sidecars,
        "stale_removed": removed,
        "frx_preserved": sorted(frx_preserved),
        "unchanged_skipped": sorted(unchanged),
        "export_fallbacks": skipped,
        "failures": failed,
        "document_modules": document_map,
        "components": components,
    }


def _export_form(comp, entry: dict[str, Any], target_dir: Path, target: Path) -> bool:
    """Export a UserForm, keeping the existing ``.frx`` when nothing changed.

    MSForms ``.frx`` binaries are **not reproducible**: exporting an untouched
    form twice yields files of identical length whose bytes differ in a
    handful of places (uninitialised padding and cached handles — measured at
    19 bytes of 3096 on one form). Rewriting them every run would
    churn six binary files in every commit and bury the real diff.

    So the form is exported to a temporary directory first. If the ``.frm``
    text and the generated manifest are both byte-identical to what is already
    on disk, the form has not changed and the existing ``.frx`` is left alone.
    Otherwise the fresh ``.frx`` is taken.

    Caveat: a change confined entirely to the ``.frx`` (an embedded picture
    replaced by one of exactly the same size, say) with no corresponding
    change in the ``.frm`` or the control list would not be picked up. That
    trade is deliberate — the alternative is six false binary diffs per run.

    Returns True if the existing ``.frx`` was preserved.
    """
    name = entry["name"]
    manifest_path = target_dir / f"{name}.manifest.md"
    frx_target = target_dir / f"{name}.frx"

    new_manifest = build_form_manifest(comp, entry)

    with tempfile.TemporaryDirectory(prefix="vbaexport-") as tmpdir:
        tmp_frm = Path(tmpdir) / f"{name}.frm"
        comp.Export(str(tmp_frm))
        tmp_frx = Path(tmpdir) / f"{name}.frx"

        new_frm_bytes = tmp_frm.read_bytes()
        old_frm_bytes = target.read_bytes() if target.exists() else None
        old_manifest = (
            manifest_path.read_text(encoding="utf-8") if manifest_path.exists() else None
        )

        unchanged = (
            old_frm_bytes == new_frm_bytes
            and old_manifest == new_manifest
            and frx_target.exists()
        )

        # Write the .frm verbatim -- never re-encode, the bytes must round-trip.
        target.write_bytes(new_frm_bytes)
        _write_text(manifest_path, new_manifest)

        if tmp_frx.exists():
            if unchanged:
                log.debug("%s unchanged; keeping existing .frx", name)
                return True
            shutil.copy2(tmp_frx, frx_target)
        elif frx_target.exists() and not unchanged:
            # The form no longer has an .frx (all layout inlined); drop the stale one.
            frx_target.unlink()

    return False


def _remove_stale(root: Path, components: list[dict[str, Any]], manifests: list[str]) -> list[str]:
    """Delete exported files for components that no longer exist."""
    expected = {f"{c['subdir']}/{c['filename']}" for c in components}
    # Forms bring a .frx and a manifest along with the .frm.
    for c in components:
        if c["type_id"] == CT_MSFORM:
            expected.add(f"forms/{c['name']}.frx")
            expected.add(f"forms/{c['name']}.manifest.md")

    removed: list[str] = []
    for sub in SUBDIRS:
        folder = root / sub
        if not folder.is_dir():
            continue
        for path in folder.iterdir():
            if not path.is_file():
                continue
            rel = f"{sub}/{path.name}"
            if rel not in expected:
                path.unlink()
                removed.append(rel)
                log.info("removed stale export %s", rel)
    return sorted(removed)


def build_form_manifest(component, entry: dict[str, Any]) -> str:
    """Human-readable control listing for a UserForm.

    The ``.frx`` holds the real layout as opaque binary, so this manifest is
    the only diffable record of a form's controls. Controls are sorted by name
    for stable diffs; ``tabindex`` preserves the design order.
    """
    described = describe_controls(component)
    name = entry["name"]

    lines: list[str] = [
        f"# UserForm `{name}`",
        "",
        "Generated by `tools/export_vba.py` — do not edit by hand.",
        "",
        f"- Code file: `{name}.frm`",
        f"- Layout binary: `{name}.frx` (not diffable)",
        f"- Code lines: {entry.get('line_count')}",
    ]

    form_props = described.get("form") or {}
    if form_props:
        detail = ", ".join(f"{k}={v!r}" for k, v in sorted(form_props.items()))
        lines.append(f"- Form properties: {detail}")

    if not described.get("available"):
        lines += [
            "",
            "## Controls",
            "",
            f"**Unavailable** — {described.get('reason')}",
            "",
            "The control layout exists only inside the `.frx` binary.",
        ]
        return "\n".join(lines) + "\n"

    controls = described["controls"]
    lines += ["", f"## Controls ({len(controls)})", ""]

    if not controls:
        lines.append("_No controls._")
        return "\n".join(lines) + "\n"

    by_type: dict[str, int] = {}
    for ctl in controls:
        by_type[ctl["type"]] = by_type.get(ctl["type"], 0) + 1
    lines.append(
        "Types: " + ", ".join(f"{t} ×{n}" for t, n in sorted(by_type.items()))
    )
    lines += ["", "| Name | Type | Caption | Tab | Position (L,T) | Size (W×H) | Notes |",
              "|---|---|---|---|---|---|---|"]

    for ctl in controls:
        caption = str(ctl.get("caption", "") or "").replace("|", "\\|").replace("\n", " ")
        if len(caption) > 40:
            caption = caption[:37] + "..."
        position = (
            f"{ctl['left']},{ctl['top']}" if "left" in ctl and "top" in ctl else ""
        )
        size = f"{ctl['width']}×{ctl['height']}" if "width" in ctl and "height" in ctl else ""
        notes = []
        if ctl.get("visible") is False:
            notes.append("hidden")
        if ctl.get("enabled") is False:
            notes.append("disabled")
        if ctl.get("controltiptext"):
            notes.append(f"tip: {ctl['controltiptext']}")
        if ctl.get("tag"):
            notes.append(f"tag: {ctl['tag']}")
        lines.append(
            f"| `{ctl.get('name')}` | {ctl.get('type')} | {caption} | "
            f"{ctl.get('tabindex', '')} | {position} | {size} | "
            f"{'; '.join(str(n) for n in notes)} |"
        )

    return "\n".join(lines) + "\n"


def gitignore_entry_for(workbook_path: str | os.PathLike[str]) -> str:
    """The .gitignore line that excludes a scratch workbook's export tree."""
    return f"vba/{Path(workbook_path).stem}/"


def remove_export_tree(workbook_path: str | os.PathLike[str], vba_dir: Path | None = None) -> bool:
    """Delete a workbook's whole export tree. Callers must confirm first."""
    root = export_root_for(workbook_path, vba_dir)
    if not root.is_dir():
        return False
    shutil.rmtree(root)
    return True
