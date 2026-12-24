"""
VBA callback code generation engine for Office RibbonX controls.
"""

from ..config import __app_name__, __version__
from ..constants import RE_MACRO_VALID
from ..models.ribbon_node import RibbonNode

DYNAMIC_CALLBACK_ATTRS = (
    "getEnabled",
    "getVisible",
    "getLabel",
    "getPressed",
    "getImage",
    "getSupertip",
    "getText",
    "getContent",
)

# Control types sharing the same RibbonX callback signature.
_SIGNATURE_GROUP = {
    "checkBox": "pressed",
    "toggleButton": "pressed",
    "dropDown": "selection",
    "gallery": "selection",
    "editBox": "text",
    "comboBox": "text",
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


def _collect_callbacks(
    root_node: RibbonNode,
) -> tuple[dict[str, list[tuple[str, str]]], list[tuple[str, str]]]:
    """Single-pass scan returning `(grouped_valid, invalid_list)` with case-insensitive VBA dedup."""
    grouped: dict[str, list[tuple[str, str]]] = {}
    canonical_name: dict[str, str] = {}
    invalid: list[tuple[str, str]] = []
    for macro, label, n_type in _iter_macro_controls(root_node):
        if RE_MACRO_VALID.match(macro):
            key = macro.lower()
            canon = canonical_name.setdefault(key, macro)
            grouped.setdefault(canon, []).append((label, n_type))
        else:
            invalid.append((macro, label))
    return grouped, invalid


def _callbacks_from_grouped(
    grouped: dict[str, list[tuple[str, str]]],
) -> list[tuple[str, str, str]]:
    callbacks = []
    for macro, uses in grouped.items():
        labels = ", ".join(dict.fromkeys(label for label, _t in uses))
        callbacks.append((macro, labels, uses[0][1]))
    return sorted(callbacks)


def extract_ribbon_callbacks(root_node: RibbonNode) -> list[tuple[str, str, str]]:
    """
    Return sorted `(macro_name, display_labels, node_type)` tuples, one per unique macro.
    `node_type` is the first control (tree order) using the macro; it decides the signature.
    """
    grouped, _invalid = _collect_callbacks(root_node)
    return _callbacks_from_grouped(grouped)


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
    elif n_type in ("editBox", "comboBox"):
        vba_lines.append(f"Sub {proc_name}(control As IRibbonControl, text As String)")
        vba_lines.append(
            f'    MsgBox "Entered text for \'" & control.Id & "\': " & text, vbInformation, "Ribbon Input"'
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
    Return `(attr_name, macro_name, display_label)` tuples for `onLoad` and `get*` dynamic callbacks,
    deduplicated by macro name (case-insensitive, matching VBA identifier rules).
    """
    found: list[tuple[str, str, str]] = []
    seen_macros: set[str] = set()
    on_load = (
        root_node.attributes.get("onLoad")
        or root_node.preserved_blocks.get("customui_attribs", {}).get("onLoad")
        or ""
    ).strip()
    if on_load and RE_MACRO_VALID.match(on_load):
        found.append(("onLoad", on_load, "customUI"))
        seen_macros.add(on_load.lower())

    def scan(node: RibbonNode) -> None:
        for attr in DYNAMIC_CALLBACK_ATTRS:
            val = (node.attributes.get(attr) or "").strip()
            key = val.lower()
            if val and RE_MACRO_VALID.match(val) and key not in seen_macros:
                seen_macros.add(key)
                found.append((attr, val, node.label or node.node_id))
        for child in node.children:
            scan(child)

    scan(root_node)
    return found


def generate_dynamic_callback_stub(attr_name: str, macro_name: str, label: str = "") -> str:
    """Generate a VBA callback stub for `onLoad` or a `get*` dynamic attribute."""
    if "." in macro_name:
        mod_hint, proc_name = macro_name.rsplit(".", 1)
        mod_suffix = f" -> Place in module: [{mod_hint}]"
    else:
        proc_name = macro_name
        mod_suffix = ""
    safe_label = _vba_string(label or proc_name)
    if attr_name == "onLoad":
        return "\n".join(
            [
                "Public gRibbon As IRibbonUI",
                "",
                f"' Callback for customUI.onLoad{mod_suffix}",
                f"Sub {proc_name}(ribbon As IRibbonUI)",
                "    Set gRibbon = ribbon",
                "End Sub",
                "",
                'Sub InvalidateRibbon(Optional controlId As String = "")',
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
        "getContent": '"<menu xmlns=""http://schemas.microsoft.com/office/2009/07/customui""></menu>"',
    }.get(attr_name, "True")
    return "\n".join(
        [
            f"' Dynamic {attr_name} callback for [{label}]{mod_suffix}",
            f"Sub {proc_name}(control As IRibbonControl, ByRef returnedVal)",
            f"    returnedVal = {default_expr}",
            "End Sub",
        ]
    )


def generate_vba_code(root_node: RibbonNode) -> str:
    """Generate a complete VBA Module snippet with IRibbonControl callback stubs."""
    grouped, invalid = _collect_callbacks(root_node)
    callbacks = _callbacks_from_grouped(grouped)
    dyn_callbacks = extract_dynamic_callbacks(root_node)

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
            "' Insert an Event under a control in the tree and assign its VBA callback in the Event pane."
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
