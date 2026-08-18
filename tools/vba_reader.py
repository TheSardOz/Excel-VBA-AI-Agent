"""Read-only discovery of a workbook's VBA project.

Nothing here writes to the workbook or the VBProject. Components are listed and
their source read; import, remove and edit belong to a later guide.

Gate (constraint 5): :func:`get_vbproject` refuses to continue on a
password-protected project rather than crashing deeper in.

Requires the Trust Center "Trust access to the VBA project object model"
setting (constraint 1) — checked by ``tools/check_environment.py``.
"""

from __future__ import annotations

import logging
from typing import Any

log = logging.getLogger(__name__)

# vbext_ComponentType
CT_STD_MODULE = 1
CT_CLASS_MODULE = 2
CT_MSFORM = 3
CT_ACTIVEX_DESIGNER = 11
CT_DOCUMENT = 100

COMPONENT_TYPES = {
    CT_STD_MODULE: "standard module",
    CT_CLASS_MODULE: "class module",
    CT_MSFORM: "UserForm",
    CT_ACTIVEX_DESIGNER: "ActiveX designer",
    CT_DOCUMENT: "document",
}

# vbext_ProjectProtection
PROTECTION_NONE = 0
PROTECTION_LOCKED = 1

# Where each component type lands under vba/<WorkbookName>/ and with which
# extension. Document modules are split further (workbook vs worksheet) by the
# caller, which needs the workbook handle to tell them apart.
LAYOUT = {
    CT_STD_MODULE: ("modules", ".bas"),
    CT_CLASS_MODULE: ("classes", ".cls"),
    CT_MSFORM: ("forms", ".frm"),
    CT_ACTIVEX_DESIGNER: ("forms", ".frm"),
    CT_DOCUMENT: ("worksheets", ".cls"),
}

# MSForms controls all arrive as generic CDispatch, so the real type has to be
# recovered from the COM class id. Verified against the live workbook; the
# interface-name fallback below covers anything not in this table.
CONTROL_CLSIDS = {
    "{978C9E23-D4B0-11CE-BF2D-00AA003F40D0}": "Label",
    "{8BD21D10-EC42-11CE-9E0D-00AA006002F3}": "TextBox",
    "{8BD21D20-EC42-11CE-9E0D-00AA006002F3}": "ListBox",
    "{8BD21D30-EC42-11CE-9E0D-00AA006002F3}": "ComboBox",
    "{8BD21D40-EC42-11CE-9E0D-00AA006002F3}": "CheckBox",
    "{8BD21D50-EC42-11CE-9E0D-00AA006002F3}": "OptionButton",
    "{8BD21D60-EC42-11CE-9E0D-00AA006002F3}": "ToggleButton",
    "{D7053240-CE69-11CD-A777-00DD01143C57}": "CommandButton",
    "{6E182020-F460-11CE-9BCD-00AA00608E01}": "Frame",
    "{4C599241-6926-101B-9992-00000B65C6F9}": "Image",
    "{79176FB0-B7F2-11CE-97EF-00AA006D2776}": "SpinButton",
    "{DFD181E0-5E2F-11CE-A449-00AA004A803D}": "ScrollBar",
    "{46E31370-3F7A-11CE-BED6-00AA00611080}": "MultiPage",
    "{EAE50EB0-4A62-11CE-BED6-00AA00611080}": "TabStrip",
}

# Fallback: the type-library interface name, minus MSForms' internal prefixes.
CONTROL_INTERFACES = {
    "ILabelControl": "Label",
    "IMdcText": "TextBox",
    "IMdcList": "ListBox",
    "IMdcCombo": "ComboBox",
    "IMdcCheckBox": "CheckBox",
    "IMdcOptionButton": "OptionButton",
    "IMdcToggleButton": "ToggleButton",
    "ICommandButton": "CommandButton",
    "IOptionFrame": "Frame",
    "IImage": "Image",
    "ISpinButton": "SpinButton",
    "IScrollBar": "ScrollBar",
    "IMultiPage": "MultiPage",
    "ITabStrip": "TabStrip",
}


class VBAProjectError(RuntimeError):
    """Base class for VBA project access failures."""


class VBAProjectProtectedError(VBAProjectError):
    """Constraint 5: the project is password protected and cannot be read."""


class VBAProjectInaccessibleError(VBAProjectError):
    """VBProject could not be reached — usually Trust Center (constraint 1)."""


def get_vbproject(wb):
    """Return the VBProject, or raise with an actionable message.

    This is the Phase 4 gate. Call it before anything else touches VBA.
    """
    try:
        vbp = wb.VBProject
    except Exception as exc:
        raise VBAProjectInaccessibleError(
            f"cannot reach VBProject on {wb.Name!r}: {exc}. "
            'Enable Excel -> File -> Options -> Trust Center -> Trust Center Settings '
            '-> Macro Settings -> "Trust access to the VBA project object model", '
            "then re-run tools/check_environment.py."
        ) from exc

    try:
        protection = int(vbp.Protection)
    except Exception as exc:
        raise VBAProjectInaccessibleError(
            f"VBProject on {wb.Name!r} did not report its protection state: {exc}"
        ) from exc

    if protection == PROTECTION_LOCKED:
        raise VBAProjectProtectedError(
            f"the VBA project in {wb.Name!r} is password protected and cannot be "
            "read. Remove the password manually in the VBE "
            "(Tools -> VBAProject Properties -> Protection), save, and retry. "
            "This tool will not attempt to bypass it."
        )

    return vbp


def _document_kind(wb, component_name: str) -> tuple[str, str | None]:
    """Split document modules into the workbook module and worksheet modules.

    Returns ``(subdir, sheet_name)``. Document modules are identified by their
    VBA **code name**, which is not the sheet's display name.
    """
    try:
        if component_name == wb.CodeName:
            return "workbook", None
    except Exception:
        if component_name == "ThisWorkbook":
            return "workbook", None

    try:
        for ws in wb.Worksheets:
            if ws.CodeName == component_name:
                return "worksheets", ws.Name
    except Exception as exc:
        log.debug("could not match %r to a worksheet: %s", component_name, exc)

    # A chart sheet or an orphaned document module still belongs with the docs.
    return "worksheets", None


def list_components(wb) -> list[dict[str, Any]]:
    """Every VBA component: name, type, line count, and its export target.

    Read-only. Does not touch the code beyond counting lines.
    """
    vbp = get_vbproject(wb)
    components: list[dict[str, Any]] = []

    for comp in vbp.VBComponents:
        type_id = int(comp.Type)
        entry: dict[str, Any] = {
            "name": comp.Name,
            "type_id": type_id,
            "type": COMPONENT_TYPES.get(type_id, f"unknown({type_id})"),
        }

        try:
            code_module = comp.CodeModule
            entry["line_count"] = int(code_module.CountOfLines)
            entry["declaration_lines"] = int(code_module.CountOfDeclarationLines)
        except Exception as exc:
            entry["line_count"] = None
            entry["declaration_lines"] = None
            entry["read_error"] = f"CodeModule unreadable: {exc}"

        entry["has_code"] = bool(entry.get("line_count"))

        subdir, extension = LAYOUT.get(type_id, ("modules", ".bas"))
        if type_id == CT_DOCUMENT:
            subdir, sheet_name = _document_kind(wb, comp.Name)
            entry["sheet_name"] = sheet_name
            entry["document_kind"] = "workbook" if subdir == "workbook" else "worksheet"
        entry["subdir"] = subdir
        entry["filename"] = f"{comp.Name}{extension}"

        if type_id == CT_MSFORM:
            try:
                entry["control_count"] = int(comp.Designer.Controls.Count)
            except Exception as exc:
                entry["control_count"] = None
                entry.setdefault("notes", []).append(f"Designer unavailable: {exc}")

        components.append(entry)

    return components


def read_component(wb, name: str) -> str:
    """Full source of one component, via ``CodeModule.Lines``.

    Returns an empty string for a component with no code (an empty worksheet
    module, for instance) — ``Lines(1, 0)`` is not valid.
    """
    vbp = get_vbproject(wb)
    try:
        comp = vbp.VBComponents(name)
    except Exception as exc:
        raise VBAProjectError(f"no VBA component named {name!r}: {exc}") from exc

    code_module = comp.CodeModule
    count = int(code_module.CountOfLines)
    if count == 0:
        return ""
    return code_module.Lines(1, count)


def control_type(ctl) -> str:
    """Best-effort MSForms control type name for a Designer control."""
    try:
        import pythoncom

        clsid = str(ctl._oleobj_.QueryInterface(pythoncom.IID_IPersist).GetClassID())
        if clsid.upper() in CONTROL_CLSIDS:
            return CONTROL_CLSIDS[clsid.upper()]
    except Exception:
        clsid = None

    try:
        interface = ctl._oleobj_.GetTypeInfo().GetDocumentation(-1)[0]
        if interface in CONTROL_INTERFACES:
            return CONTROL_INTERFACES[interface]
        # Unknown but recognisable: IFoo -> Foo
        if interface.startswith("I") and len(interface) > 1:
            return interface[1:]
        return interface
    except Exception:
        return "unknown"


# Properties worth recording for a control. Read defensively — not every
# control supports every one.
CONTROL_PROPERTIES = (
    "Caption",
    "ControlTipText",
    "Tag",
    "TabIndex",
    "Visible",
    "Enabled",
    "Left",
    "Top",
    "Width",
    "Height",
)


def describe_controls(component) -> dict[str, Any]:
    """Describe a UserForm's controls for its manifest.

    Controls are sorted by name so the manifest is a stable diff surface;
    ``TabIndex`` is recorded so the design order is not lost.
    """
    try:
        designer = component.Designer
    except Exception as exc:
        return {
            "available": False,
            "reason": f"Designer inaccessible ({exc}); layout is in the .frx binary",
            "controls": [],
        }

    form_props: dict[str, Any] = {}
    for prop in ("Caption", "Width", "Height", "BackColor"):
        try:
            form_props[prop] = designer.Properties(prop).Value
        except Exception:
            try:
                form_props[prop] = getattr(designer, prop)
            except Exception:
                pass

    controls: list[dict[str, Any]] = []
    try:
        for ctl in designer.Controls:
            entry: dict[str, Any] = {}
            try:
                entry["name"] = ctl.Name
            except Exception:
                entry["name"] = "<unreadable>"
            entry["type"] = control_type(ctl)
            for prop in CONTROL_PROPERTIES:
                try:
                    value = getattr(ctl, prop)
                except Exception:
                    continue
                if value is None or value == "":
                    continue
                if isinstance(value, float):
                    value = round(value, 2)
                entry[prop.lower()] = value
            controls.append(entry)
    except Exception as exc:
        return {
            "available": False,
            "reason": f"control enumeration failed ({exc}); layout is in the .frx binary",
            "controls": controls,
            "form": form_props,
        }

    controls.sort(key=lambda c: str(c.get("name", "")))
    return {"available": True, "controls": controls, "form": form_props}


def project_summary(wb) -> dict[str, Any]:
    """Counts and totals for the whole project, for reports."""
    components = list_components(wb)
    by_type: dict[str, int] = {}
    for c in components:
        by_type[c["type"]] = by_type.get(c["type"], 0) + 1
    return {
        "workbook": wb.Name,
        "project_name": get_vbproject(wb).Name,
        "component_count": len(components),
        "by_type": by_type,
        "total_lines": sum(c.get("line_count") or 0 for c in components),
        "components": components,
    }
