"""
VBA callback code generation engine for Office RibbonX controls.

Designed cleanly alongside future pywin32/COM VBA integration (`vba_com.py`)
so extracted callback signatures can be compared against or injected into
live Office `VBProject.VBComponents`.
"""

from dataclasses import dataclass

from ..config import __app_name__, __version__
from ..constants import RE_MACRO_VALID
from ..models.ribbon_node import MACRO_CONTROL_TYPES, RibbonNode, macro_attr_key

DYNAMIC_CALLBACK_ATTRS = (
    "getEnabled",
    "getVisible",
    "getLabel",
    "getPressed",
    "getImage",
    "getSupertip",
    "getText",
)


@dataclass(frozen=True)
class CallbackBinding:
    """Unified descriptor for any RibbonX callback (`onAction`, `onChange`, `onLoad`, `get*`)."""

    node: RibbonNode
    attr_name: str
    macro_name: str
    control_label: str
    control_type: str
    category: str  # "action" | "dynamic"

    @property
    def binding_key(self) -> tuple[int, str]:
        return (id(self.node), self.attr_name)

# Control types sharing the same RibbonX callback signature.
_SIGNATURE_GROUP = {
    "checkBox": "pressed",
    "toggleButton": "pressed",
    "dropDown": "selection",
    "gallery": "selection",
    "editBox": "text",
}


def signature_group(node_type: str) -> str:
    """Callback signature family of a control type: button / pressed / selection / text."""
    return _SIGNATURE_GROUP.get(node_type, "button")


def _iter_macro_controls(root_node: RibbonNode):
    """Yield `(macro_name, display_label, node_type)` for every control with a callback, in tree order."""

    def scan_node(node: RibbonNode):
        macro = node.attributes.get("onAction") or node.attributes.get("onChange")
        if macro:
            yield macro, node.label or node.node_id, node.node_type
        for child in node.children:
            yield from scan_node(child)

    yield from scan_node(root_node)


def _group_valid_callbacks(root_node: RibbonNode) -> dict[str, list[tuple[str, str]]]:
    """Group valid macros -> `[(label, node_type), ...]` so a shared callback yields ONE Sub."""
    grouped: dict[str, list[tuple[str, str]]] = {}
    for macro, label, n_type in _iter_macro_controls(root_node):
        if RE_MACRO_VALID.match(macro):
            grouped.setdefault(macro, []).append((label, n_type))
    return grouped


def extract_ribbon_callbacks(root_node: RibbonNode) -> list[tuple[str, str, str]]:
    """
    Return sorted `(macro_name, display_labels, node_type)` tuples, one per unique macro.
    `node_type` is the first control (tree order) using the macro; it decides the signature.
    """
    callbacks = []
    for macro, uses in _group_valid_callbacks(root_node).items():
        labels = ", ".join(dict.fromkeys(label for label, _t in uses))
        callbacks.append((macro, labels, uses[0][1]))
    return sorted(callbacks)


def _vba_string(text: str) -> str:
    """Escape text for embedding inside a VBA string literal."""
    return text.replace('"', '""')


def _callback_stub_lines(proc_name: str, n_type: str, label: str) -> list[str]:
    """`Sub ... End Sub` lines with the RibbonX callback signature `n_type` needs."""
    vba_lines: list[str] = []
    safe_label = _vba_string(label)
    if n_type in ("checkBox", "toggleButton"):
        vba_lines.append(f"Sub {proc_name}(control As IRibbonControl, pressed As Boolean)")
        vba_lines.append(
            f'    MsgBox "Control \'" & control.Id & "\' state: " & pressed, vbInformation, "Ribbon Callback"'
        )
        vba_lines.append("    ' Add your execution logic here...")
        vba_lines.append("End Sub")
    elif n_type in ("dropDown", "gallery"):
        vba_lines.append(
            f"Sub {proc_name}(control As IRibbonControl, id As String, index As Integer)"
        )
        vba_lines.append(
            f'    MsgBox "Selected Item ID: \'" & id & "\' (Index: " & index & ")", vbInformation, "Dropdown Select"'
        )
        vba_lines.append("    ' Add your execution logic here...")
        vba_lines.append("End Sub")
    elif n_type == "editBox":
        vba_lines.append(f"Sub {proc_name}(control As IRibbonControl, text As String)")
        vba_lines.append(
            f'    MsgBox "Entered text for \'" & control.Id & "\': " & text, vbInformation, "EditBox Input"'
        )
        vba_lines.append("    ' Add your execution logic here...")
        vba_lines.append("End Sub")
    else:
        vba_lines.append(f"Sub {proc_name}(control As IRibbonControl)")
        vba_lines.append(
            f'    MsgBox "Button clicked: \'" & control.Id & "\' (\'{safe_label}\')", vbInformation, "Ribbon Callback"'
        )
        vba_lines.append("    ' Add your execution logic here...")
        vba_lines.append("End Sub")
    return vba_lines


def generate_callback_stub(macro_name: str, node_type: str, label: str = "") -> str:
    """Callback stub for ONE control; a `Module.` prefix moves into the comment line."""
    if "." in macro_name:
        mod_hint, proc_name = macro_name.rsplit(".", 1)
        head = (
            f"' Callback for control: [{label}] (Type: {node_type}) -> Place in module: [{mod_hint}]"
        )
    else:
        proc_name = macro_name
        head = f"' Callback for control: [{label}] (Type: {node_type})"
    return "\n".join([head, *_callback_stub_lines(proc_name, node_type, label)])


def extract_dynamic_callbacks(root_node: RibbonNode) -> list[tuple[str, str, str]]:
    """
    Return `(attr_name, macro_name, display_label)` tuples for `onLoad` and `get*` dynamic callbacks.
    """
    found: list[tuple[str, str, str]] = []
    seen: set[tuple[str, str]] = set()
    on_load = (
        root_node.attributes.get("onLoad")
        or root_node.preserved_blocks.get("customui_attribs", {}).get("onLoad")
        or ""
    ).strip()
    if on_load and RE_MACRO_VALID.match(on_load):
        found.append(("onLoad", on_load, "customUI"))
        seen.add(("onLoad", on_load))

    def scan(node: RibbonNode) -> None:
        for attr in DYNAMIC_CALLBACK_ATTRS:
            val = (node.attributes.get(attr) or "").strip()
            if val and RE_MACRO_VALID.match(val) and (attr, val) not in seen:
                seen.add((attr, val))
                found.append((attr, val, node.label or node.node_id))
        for child in node.children:
            scan(child)

    scan(root_node)
    return found


def generate_dynamic_callback_stub(attr_name: str, macro_name: str, label: str = "") -> str:
    """Generate a VBA callback stub for `onLoad` or a `get*` dynamic attribute."""
    proc_name = macro_name.rsplit(".", 1)[-1]
    safe_label = _vba_string(label or proc_name)
    if attr_name == "onLoad":
        return "\n".join(
            [
                "Public gRibbon As IRibbonUI",
                "",
                f"' Callback for customUI.onLoad",
                f"Sub {proc_name}(ribbon As IRibbonUI)",
                "    Set gRibbon = ribbon",
                "End Sub",
                "",
                "Sub InvalidateRibbon(Optional controlId As String = \"\")",
                "    If Not gRibbon Is Nothing Then",
                "        If Len(controlId) > 0 Then",
                "            gRibbon.InvalidateControl controlId",
                "        Else",
                "            gRibbon.Invalidate",
                "        End If",
                "    End If",
                "End Sub",
            ]
        )
    default_expr = {
        "getEnabled": "True",
        "getVisible": "True",
        "getPressed": "False",
        "getLabel": f'"{safe_label}"',
        "getSupertip": f'"{safe_label}"',
        "getText": f'"{safe_label}"',
        "getImage": '"HappyFace"',
    }.get(attr_name, "True")
    return "\n".join(
        [
            f"' Dynamic {attr_name} callback for [{label}]",
            f"Sub {proc_name}(control As IRibbonControl, ByRef returnedVal)",
            f"    returnedVal = {default_expr}",
            "End Sub",
        ]
    )


def extract_all_callback_bindings(
    root_node: RibbonNode, *, include_unassigned: bool = True
) -> list[CallbackBinding]:
    """
    Return every RibbonX callback binding in tree order:
    - `onLoad` on `<customUI>` when configured
    - Primary action (`onAction` / `onChange`) on interactive controls (even when empty if `include_unassigned`)
    - Every configured dynamic callback (`getEnabled`, `getVisible`, `getLabel`, `getPressed`, `getImage`, `getSupertip`, `getText`)
    """
    bindings: list[CallbackBinding] = []
    on_load = (
        root_node.attributes.get("onLoad")
        or root_node.preserved_blocks.get("customui_attribs", {}).get("onLoad")
        or ""
    ).strip()
    if on_load:
        bindings.append(
            CallbackBinding(
                node=root_node,
                attr_name="onLoad",
                macro_name=on_load,
                control_label="Ribbon (customUI)",
                control_type="customUI",
                category="dynamic",
            )
        )

    def scan(node: RibbonNode) -> None:
        if node.node_type != "root":
            label = node.label or node.attributes.get("idMso") or node.node_id
            if node.node_type in MACRO_CONTROL_TYPES:
                primary_attr = macro_attr_key(node.node_type)
                val = (node.attributes.get(primary_attr) or "").strip()
                if val or include_unassigned:
                    bindings.append(
                        CallbackBinding(
                            node=node,
                            attr_name=primary_attr,
                            macro_name=val,
                            control_label=label,
                            control_type=node.node_type,
                            category="action",
                        )
                    )
            for d_attr in DYNAMIC_CALLBACK_ATTRS:
                val = (node.attributes.get(d_attr) or "").strip()
                if val:
                    bindings.append(
                        CallbackBinding(
                            node=node,
                            attr_name=d_attr,
                            macro_name=val,
                            control_label=label,
                            control_type=node.node_type,
                            category="dynamic",
                        )
                    )
        for child in node.children:
            scan(child)

    scan(root_node)
    return bindings


def generate_binding_stub(binding: CallbackBinding, *, macro_override: str = "") -> str:
    """Generate a ready-to-paste or COM-insertable VBA callback stub for any `CallbackBinding`."""
    macro = (macro_override or binding.macro_name or "").strip()
    if not macro:
        return ""
    if binding.attr_name in ("onAction", "onChange"):
        return generate_callback_stub(macro, binding.control_type, binding.control_label)
    return generate_dynamic_callback_stub(binding.attr_name, macro, binding.control_label)


def generate_vba_code(root_node: RibbonNode) -> str:
    """Generate a complete VBA Module snippet with IRibbonControl callback stubs."""
    grouped = _group_valid_callbacks(root_node)
    callbacks = extract_ribbon_callbacks(root_node)
    dyn_callbacks = extract_dynamic_callbacks(root_node)
    invalid = [
        (macro, label)
        for macro, label, _t in _iter_macro_controls(root_node)
        if not RE_MACRO_VALID.match(macro)
    ]

    vba_lines = [
        "'==============================================================================",
        f"' VBA CALLBACK MODULE - GENERATED BY {__app_name__.upper()} V{__version__}",
        "' Target Office Version: Microsoft Office 2010 - 2024 / Microsoft 365",
        "' Instructions: Open Office (Excel/Word/PowerPoint) -> Press Alt+F11",
        "'               Insert -> Module -> Paste this entire snippet.",
        "'==============================================================================",
        "Option Explicit",
        "",
    ]

    for macro, label in invalid:
        vba_lines.append(
            f"' [Warning]: Skipped invalid macro name '{macro}' on control [{label}] - "
            "use letters, digits, '_' (optionally Module.SubName)."
        )
    if invalid:
        vba_lines.append("")

    if not callbacks and not dyn_callbacks:
        vba_lines.append("' [Notice]: No control has a Macro Callback assigned yet.")
        vba_lines.append(
            "' Right-click any control -> 'Macro ▸ Assign from VBA...' or 'Generate Callback Stub...'."
        )
        return "\n".join(vba_lines)

    for attr_name, macro_name, label in dyn_callbacks:
        vba_lines.append(generate_dynamic_callback_stub(attr_name, macro_name, label))
        vba_lines.append("")

    for macro_name, label, n_type in callbacks:
        if "." in macro_name:
            mod_hint, proc_name = macro_name.rsplit(".", 1)
            vba_lines.append(
                f"' Callback for control: [{label}] (Type: {n_type}) -> Place in module: [{mod_hint}]"
            )
        else:
            proc_name = macro_name
            vba_lines.append(f"' Callback for control: [{label}] (Type: {n_type})")

        sig_groups = {signature_group(t) for _l, t in grouped[macro_name]}
        if len(sig_groups) > 1:
            mixed = ", ".join(dict.fromkeys(t for _l, t in grouped[macro_name]))
            vba_lines.append(
                f"' [Warning]: '{macro_name}' is shared by controls needing different signatures "
                f"({mixed}). Use a separate macro per control type."
            )

        vba_lines.extend(_callback_stub_lines(proc_name, n_type, label))
        vba_lines.append("")

    return "\n".join(vba_lines)
