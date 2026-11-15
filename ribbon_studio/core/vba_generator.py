"""
VBA callback code generation engine for Office RibbonX controls.

Designed cleanly alongside future pywin32/COM VBA integration (`vba_com.py`)
so extracted callback signatures can be compared against or injected into
live Office `VBProject.VBComponents`.
"""

from ..constants import RE_MACRO_VALID
from ..models.ribbon_node import RibbonNode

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


def generate_vba_code(root_node: RibbonNode) -> str:
    """Generate a complete VBA Module snippet with IRibbonControl callback stubs."""
    grouped = _group_valid_callbacks(root_node)
    callbacks = extract_ribbon_callbacks(root_node)
    invalid = [
        (macro, label)
        for macro, label, _t in _iter_macro_controls(root_node)
        if not RE_MACRO_VALID.match(macro)
    ]

    vba_lines = [
        "'==============================================================================",
        "' VBA CALLBACK MODULE - GENERATED BY EASY RIBBON DESIGNER STUDIO V3.0",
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

    if not callbacks:
        vba_lines.append("' [Notice]: No control has a Macro Callback assigned yet.")
        vba_lines.append(
            "' Right-click any button/dropdown/editbox -> 'Set Macro Action...' to generate code."
        )
        return "\n".join(vba_lines)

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
