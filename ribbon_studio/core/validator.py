"""
Model and XML schema validation engine for Office customUI / customUI14 Ribbon designs.
"""

import xml.etree.ElementTree as ET

from ..constants import RE_MACRO_VALID
from ..models.ribbon_node import RE_NODE_ID, RibbonNode
from .xml_engine import strip_xml_namespace

# Containers with no onAction / onChange in the customUI schema (their inner buttons have them).
_NO_MACRO_TAGS = ("menu", "splitButton")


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
        if tag != "root":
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

            img_id = attrs.get("image")
            if img_id and custom_icons is not None and img_id not in custom_icons:
                missing_icons.add(str(img_id))

        for child in node.children:
            walk(child)

    walk(root_node)

    if missing_icons:
        issues.append(
            f"[Missing Icon] No PNG loaded for image ID(s): {', '.join(sorted(missing_icons))}. "
            "Those controls will show no icon."
        )

    return issues


def validate_ribbon_xml(xml_content: str) -> list[str]:
    """Validate XML well-formedness, unique control IDs, root tag, and VBA macro identifiers."""
    issues: list[str] = []
    if not xml_content or not xml_content.strip():
        issues.append("XML content is empty.")
        return issues

    try:
        root = ET.fromstring(xml_content.strip())
    except ET.ParseError as e:
        line, col = e.position if hasattr(e, "position") else (1, 1)
        issues.append(f"[Syntax Error] Line {line}, Column {col}: {str(e)}")
        return issues
    except Exception as e:
        issues.append(f"[Syntax Error] Failed to parse XML: {str(e)}")
        return issues

    if strip_xml_namespace(root.tag) != "customUI":
        issues.append(
            f"[Structure] Root tag must be <customUI>, found <{strip_xml_namespace(root.tag)}>."
        )

    seen_ids: dict[str, str] = {}
    for elem in root.iter():
        elem_id = elem.attrib.get("id")
        if elem_id:
            tag = strip_xml_namespace(elem.tag)
            if elem_id in seen_ids:
                issues.append(
                    f"[Duplicate ID] Found duplicate ID: '{elem_id}' in <{seen_ids[elem_id]}> and <{tag}>. "
                    "Every control ID must be strictly unique!"
                )
            else:
                seen_ids[elem_id] = tag

        for macro_attr in ("onAction", "onChange"):
            macro = elem.attrib.get(macro_attr)
            tag = strip_xml_namespace(elem.tag)
            if macro_attr in elem.attrib and tag in _NO_MACRO_TAGS:
                issues.append(
                    f"[Schema] <{tag}> '{elem_id or tag}' cannot have {macro_attr} (not in the "
                    "customUI schema; Office may not load the Custom UI). Put the macro on a "
                    "button inside it."
                )
            elif macro and not RE_MACRO_VALID.match(macro):
                issues.append(
                    f"[Invalid Macro] Control '{elem_id or strip_xml_namespace(elem.tag)}' "
                    f"specifies invalid macro name '{macro}'."
                )

    tabs_found = any(strip_xml_namespace(el.tag) in ("tab", "tabs") for el in root.iter())
    if not tabs_found and strip_xml_namespace(root.tag) == "customUI":
        issues.append("[Warning] No <tabs> or <tab> element found. Your ribbon might appear blank.")

    return issues
