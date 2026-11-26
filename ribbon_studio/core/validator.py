"""
XML schema and structural validation engine for Office customUI14 markup.
"""

import xml.etree.ElementTree as ET

from ..constants import RE_MACRO_VALID
from .xml_engine import strip_xml_namespace

# Containers with no onAction / onChange in the customUI schema (their inner buttons have them).
_NO_MACRO_TAGS = ("menu", "splitButton")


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


def find_validation_error_lines(xml_content: str) -> dict[int, str]:
    """Return a mapping of `{1_based_line_number: issue_text}` for live editor gutter markers."""
    import re

    line_issues: dict[int, str] = {}
    if not xml_content or not xml_content.strip():
        return line_issues

    raw_lines = xml_content.splitlines()
    try:
        ET.fromstring(xml_content.strip())
    except ET.ParseError as e:
        line, col = e.position if hasattr(e, "position") else (1, 1)
        leading_blank = len(raw_lines) - len(xml_content.lstrip().splitlines())
        actual_line = max(1, min(len(raw_lines), line + leading_blank))
        line_issues[actual_line] = f"[Syntax Error] Line {actual_line}, Column {col}: {e}"
        return line_issues
    except Exception as e:
        line_issues[1] = f"[Syntax Error] {e}"
        return line_issues

    issues = validate_ribbon_xml(xml_content)
    for msg in issues:
        if msg.startswith("[Duplicate ID]"):
            m = re.search(r"Found duplicate ID: '([^']+)'", msg)
            if m:
                dup_id = m.group(1)
                pat = re.compile(rf'\bid\s*=\s*["\']{re.escape(dup_id)}["\']')
                matches = [idx + 1 for idx, ln in enumerate(raw_lines) if pat.search(ln)]
                for ln_no in matches[1:] or matches:
                    line_issues.setdefault(ln_no, msg)
        elif msg.startswith("[Invalid Macro]"):
            m = re.search(r"invalid macro name '([^']+)'", msg)
            if m:
                bad_macro = m.group(1)
                pat = re.compile(rf'\b(?:onAction|onChange)\s*=\s*["\']{re.escape(bad_macro)}["\']')
                for idx, ln in enumerate(raw_lines):
                    if pat.search(ln):
                        line_issues.setdefault(idx + 1, msg)
        elif msg.startswith("[Schema]"):
            m = re.search(r"<([A-Za-z0-9_]+)>\s+'([^']+)'", msg)
            if m:
                tag_name, ctrl_id = m.group(1), m.group(2)
                pat = re.compile(rf"<{re.escape(tag_name)}\b[^>]*\b(?:id|onAction|onChange)")
                for idx, ln in enumerate(raw_lines):
                    if pat.search(ln) and (ctrl_id in ln or tag_name in ln):
                        line_issues.setdefault(idx + 1, msg)
        elif msg.startswith("[Structure]"):
            line_issues.setdefault(1, msg)

    return line_issues
