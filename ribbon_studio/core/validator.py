"""
Model and XML schema validation engine for Office customUI / customUI14 Ribbon designs.
"""

import xml.etree.ElementTree as ET

from ..constants import RE_MACRO_VALID
from ..models.ribbon_node import RE_NODE_ID, RibbonNode
from .vba_generator import DYNAMIC_CALLBACK_ATTRS
from .xml_engine import strip_xml_namespace

# Containers with no onAction / onChange in the customUI schema (their inner buttons have them).
_NO_MACRO_TAGS = ("menu", "splitButton")
_PRESERVED_BLOCK_KEYS = ("commands", "qat", "contextualTabs", "backstage")


def validate_ribbon_model(
    root_node: RibbonNode,
    custom_icons: dict[str, bytes] | None = None,
) -> list[str]:
    """Validate an in-memory RibbonNode tree for duplicate IDs, schema rules, macros, and icons."""
    issues: list[str] = []
    if root_node is None:
        return issues

    seen_ids: dict[str, str] = {}
    missing_icons: set[str] = set()

    def walk(node: RibbonNode) -> None:
        attrs = node.attributes
        tag = node.node_type
        if tag == "root":
            on_load = (
                attrs.get("onLoad")
                or node.preserved_blocks.get("customui_attribs", {}).get("onLoad")
                or ""
            ).strip()
            if on_load and not RE_MACRO_VALID.match(on_load):
                issues.append(
                    f"[Invalid Macro] <customUI> specifies invalid onLoad macro name '{on_load}'."
                )
        else:
            is_builtin = "idMso" in attrs or "idQ" in attrs
            if not is_builtin and tag != "dialogBoxLauncher":
                nid = (node.node_id or "").strip()
                if not nid or not RE_NODE_ID.match(nid):
                    issues.append(
                        f"[Invalid ID] Control <{tag}> has invalid ID '{nid}'. "
                        "IDs must start with a letter or '_' and contain only letters, digits, and '_'."
                    )
                elif nid in seen_ids:
                    issues.append(
                        f"[Duplicate ID] Found duplicate ID: '{nid}' in <{seen_ids[nid]}> and <{tag}>. "
                        "Every control ID must be strictly unique!"
                    )
                else:
                    seen_ids[nid] = tag

            for macro_attr in ("onAction", "onChange"):
                macro = attrs.get(macro_attr)
                if macro_attr in attrs and tag in _NO_MACRO_TAGS:
                    issues.append(
                        f"[Schema] <{tag}> '{node.node_id or tag}' cannot have {macro_attr} (not in the "
                        "customUI schema; Office may not load the Custom UI). Put the macro on a "
                        "button inside it."
                    )
                elif macro and not RE_MACRO_VALID.match(str(macro)):
                    issues.append(
                        f"[Invalid Macro] Control '{node.node_id or tag}' "
                        f"specifies invalid macro name '{macro}'."
                    )

            for dyn_attr in DYNAMIC_CALLBACK_ATTRS:
                dyn_macro = (attrs.get(dyn_attr) or "").strip()
                if dyn_macro and not RE_MACRO_VALID.match(dyn_macro):
                    issues.append(
                        f"[Invalid Macro] Control '{node.node_id or tag}' "
                        f"specifies invalid {dyn_attr} macro name '{dyn_macro}'."
                    )

            if tag == "group":
                launchers = [
                    idx for idx, ch in enumerate(node.children) if ch.node_type == "dialogBoxLauncher"
                ]
                if len(launchers) > 1 or (launchers and launchers[0] != len(node.children) - 1):
                    issues.append(
                        f"[Schema] <dialogBoxLauncher> in group '{node.node_id}' must appear at most once and be the last child."
                    )

            img_id = attrs.get("image")
            if img_id and custom_icons is not None and img_id not in custom_icons:
                missing_icons.add(str(img_id))

        for child in node.children:
            walk(child)

    walk(root_node)

    # Check IDs inside preserved compartments (<backstage>, <contextualTabs>, ...) for collisions
    pb = getattr(root_node, "preserved_blocks", {})
    for key in _PRESERVED_BLOCK_KEYS:
        snippet = pb.get(key)
        if not snippet:
            continue
        try:
            blk = ET.fromstring(snippet)
        except ET.ParseError as exc:
            issues.append(f"[Syntax Error] Preserved <{key}> block is invalid XML: {exc}")
            continue
        for elem in blk.iter():
            elem_id = elem.attrib.get("id")
            if not elem_id:
                continue
            tag = strip_xml_namespace(elem.tag)
            if elem_id in seen_ids:
                issues.append(
                    f"[Duplicate ID] Found duplicate ID: '{elem_id}' in <{seen_ids[elem_id]}> and <{tag}>. "
                    "Every control ID must be strictly unique!"
                )
            else:
                seen_ids[elem_id] = tag

    if missing_icons:
        issues.append(
            f"[Missing Icon] No PNG loaded for image ID(s): {', '.join(sorted(missing_icons))}. "
            "Those controls will show no icon."
        )

    return issues


def validate_ribbon_xml(xml_content: str) -> list[str]:
    """Validate XML well-formedness, unique control IDs, root tag, and VBA macro identifiers."""
    issues: list[str] = []
    stripped = (xml_content or "").lstrip("\ufeff").strip()
    if not stripped:
        issues.append("XML content is empty.")
        return issues

    try:
        root = ET.fromstring(stripped)
    except ET.ParseError as e:
        line, col = e.position if hasattr(e, "position") else (1, 1)
        issues.append(f"[Syntax Error] Line {line}, Column {col}: {str(e)}")
        return issues
    except Exception as e:
        issues.append(f"[Syntax Error] Failed to parse XML: {str(e)}")
        return issues

    root_tag = strip_xml_namespace(root.tag)
    if root_tag != "customUI":
        issues.append(
            f"[Structure] Root tag must be <customUI>, found <{root_tag}>."
        )

    seen_ids: dict[str, str] = {}
    tabs_found = False
    has_other = False
    for elem in root.iter():
        tag = strip_xml_namespace(elem.tag)
        if tag == "tab":
            tabs_found = True
        elif tag in _PRESERVED_BLOCK_KEYS or (
            tag == "ribbon" and elem.attrib.get("startFromScratch") == "true"
        ):
            has_other = True

        elem_id = elem.attrib.get("id")
        if elem_id is not None:
            if not elem_id or not RE_NODE_ID.match(elem_id):
                issues.append(
                    f"[Invalid ID] Control <{tag}> has invalid ID '{elem_id}'. "
                    "IDs must start with a letter or '_' and contain only letters, digits, and '_'."
                )
            elif elem_id in seen_ids:
                issues.append(
                    f"[Duplicate ID] Found duplicate ID: '{elem_id}' in <{seen_ids[elem_id]}> and <{tag}>. "
                    "Every control ID must be strictly unique!"
                )
            else:
                seen_ids[elem_id] = tag

        if tag == "tabs" and not any(strip_xml_namespace(ch.tag) == "tab" for ch in elem):
            issues.append(
                "[Schema] Empty <tabs/> element is invalid in customUI schema; add a <tab> or omit <tabs>."
            )
        elif tag == "group":
            child_tags = [
                strip_xml_namespace(ch.tag)
                for ch in elem
                if isinstance(ch.tag, str) and strip_xml_namespace(ch.tag) != "documentation"
            ]
            launchers = [idx for idx, ct in enumerate(child_tags) if ct == "dialogBoxLauncher"]
            if len(launchers) > 1 or (launchers and launchers[0] != len(child_tags) - 1):
                issues.append(
                    f"[Schema] <dialogBoxLauncher> in group '{elem_id or tag}' must appear at most once and be the last child."
                )

        if tag == "customUI":
            on_load = (elem.attrib.get("onLoad") or "").strip()
            if on_load and not RE_MACRO_VALID.match(on_load):
                issues.append(
                    f"[Invalid Macro] <customUI> specifies invalid onLoad macro name '{on_load}'."
                )

        for macro_attr in ("onAction", "onChange"):
            macro = elem.attrib.get(macro_attr)
            if macro_attr in elem.attrib and tag in _NO_MACRO_TAGS:
                issues.append(
                    f"[Schema] <{tag}> '{elem_id or tag}' cannot have {macro_attr} (not in the "
                    "customUI schema; Office may not load the Custom UI). Put the macro on a "
                    "button inside it."
                )
            elif macro and not RE_MACRO_VALID.match(macro):
                issues.append(
                    f"[Invalid Macro] Control '{elem_id or tag}' "
                    f"specifies invalid macro name '{macro}'."
                )

        for dyn_attr in DYNAMIC_CALLBACK_ATTRS:
            dyn_macro = (elem.attrib.get(dyn_attr) or "").strip()
            if dyn_macro and not RE_MACRO_VALID.match(dyn_macro):
                issues.append(
                    f"[Invalid Macro] Control '{elem_id or tag}' "
                    f"specifies invalid {dyn_attr} macro name '{dyn_macro}'."
                )

    if not tabs_found and not has_other and root_tag == "customUI":
        issues.append("[Warning] No <tab> element found. Your ribbon might appear blank.")

    return issues
