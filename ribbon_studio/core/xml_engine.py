"""
Bidirectional XML <-> RibbonNode conversion engine and formatting utilities
with lossless preservation of advanced customUI14 schema blocks.
"""

import xml.etree.ElementTree as ET
from xml.dom import minidom

from ..constants import OFFICE_2007_NS, OFFICE_2010_NS
from ..models.ribbon_node import RibbonNode

_CUSTOMUI_NAMESPACES = (OFFICE_2007_NS, OFFICE_2010_NS)
# Compartments whose descendant <tab>/<tabs> elements are NOT part of the visual tree.
_NON_VISUAL_COMPARTMENTS = ("commands", "qat", "contextualTabs", "backstage")


def strip_xml_namespace(tag: str) -> str:
    """Strip XML namespace URI prefix from an ElementTree tag name."""
    if not isinstance(tag, str):
        return "__comment__"
    return tag.split("}")[-1] if "}" in tag else tag


def _parse_xml_with_comments(xml_text: str) -> ET.Element:
    """Parse XML string into an ElementTree Element while retaining `<!-- ... -->` comments."""
    parser = ET.XMLParser(target=ET.TreeBuilder(insert_comments=True))
    return ET.fromstring(xml_text, parser=parser)


def upgrade_customui_namespace(xml_content: str, target_ns: str = OFFICE_2010_NS) -> str:
    """Upgrade Office 2007 customUI namespace (2006/01) to Office 2010+ customUI14 (2009/07)."""
    if not xml_content or OFFICE_2007_NS not in xml_content:
        return xml_content
    return xml_content.replace(OFFICE_2007_NS, target_ns)


def _collect_prefixed_namespaces(xml_content: str) -> dict[str, str]:
    """Return `prefix -> uri` declarations (e.g. `xmlns:x` used by idQ) that ElementTree drops."""
    found: dict[str, str] = {}
    parser = ET.XMLPullParser(events=("start-ns",))
    try:
        parser.feed(xml_content)
        parser.close()
    except ET.ParseError:
        pass
    for _event, (prefix, uri) in parser.read_events():
        if prefix and uri not in _CUSTOMUI_NAMESPACES:
            found.setdefault(prefix, uri)
    return found


def _retarget_customui_namespace(elem: ET.Element, namespace: str) -> None:
    """Move elements from any customUI schema namespace (e.g. Office 2007) into `namespace`."""
    for el in elem.iter():
        if isinstance(el.tag, str) and el.tag.startswith("{"):
            uri, local = el.tag[1:].split("}", 1)
            if uri in _CUSTOMUI_NAMESPACES and uri != namespace:
                el.tag = f"{{{namespace}}}{local}"


def format_xml_string(xml_input: str | bytes) -> str:
    """Pretty-print XML with 4-space indentation and no blank lines."""
    raw = xml_input.encode("utf-8") if isinstance(xml_input, str) else xml_input
    parsed = minidom.parseString(raw)
    pretty = parsed.toprettyxml(indent="    ", encoding="UTF-8").decode("utf-8")
    return "\n".join(line for line in pretty.splitlines() if line.strip())


def _append_preserved_block(
    parent_elem: ET.Element, xml_snippet: str | None, namespace: str
) -> None:
    """Safely parse and append a preserved XML block string to a parent element."""
    if not xml_snippet:
        return
    try:
        block = _parse_xml_with_comments(xml_snippet)
    except Exception:
        return
    _retarget_customui_namespace(block, namespace)
    parent_elem.append(block)


def _append_comments(parent_elem: ET.Element, comments: list[str] | None) -> None:
    """Append XML comments into `parent_elem`."""
    for txt in comments or ():
        parent_elem.append(ET.Comment(txt))


def _copy_clean_attribs(source: dict, target: dict, exclude: tuple[str, ...] = ()) -> None:
    """Copy non-empty, non-internal attributes into target element attribute map."""
    for key, val in source.items():
        if key not in exclude and not key.startswith("{") and not key.startswith("_") and val:
            target[key] = str(val)


def model_to_xml(root_node: RibbonNode, namespace: str = OFFICE_2010_NS) -> str:
    """
    Serialize RibbonNode tree into XML adhering to Microsoft customUI14.xsd order:
    1. <customUI>
    2.   <commands>       (must precede <ribbon>)
    3.   <ribbon>
    4.     <qat>          (must precede <tabs>)
    5.     <tabs>         (visual tree tabs, groups, controls)
    6.     <contextualTabs> (must follow <tabs>)
    7.   <backstage>      (must follow <ribbon>)
    """
    ET.register_namespace("", namespace)

    root = ET.Element(f"{{{namespace}}}customUI")

    pb = getattr(root_node, "preserved_blocks", {})
    _copy_clean_attribs(pb.get("customui_attribs", {}), root.attrib)
    _copy_clean_attribs(root_node.attributes, root.attrib)
    # Re-declare prefixes such as `xmlns:x` referenced by idQ="x:..." values.
    for prefix, uri in pb.get("namespaces", {}).items():
        root.set(f"xmlns:{prefix}", uri)

    _append_comments(root, pb.get("customui_leading_comments"))
    _append_preserved_block(root, pb.get("documentation"), namespace)

    # 1. [VÙNG 1]: <commands> (MUST precede <ribbon>)
    _append_preserved_block(root, pb.get("commands"), namespace)

    # 2. [VÙNG 2]: <ribbon>
    ribbon = ET.SubElement(root, "ribbon")
    _copy_clean_attribs(pb.get("ribbon_attribs", {}), ribbon.attrib)
    _append_comments(ribbon, pb.get("ribbon_leading_comments"))

    # 2.1. [VÙNG 2.1]: <qat> (MUST precede <tabs>)
    _append_preserved_block(ribbon, pb.get("qat"), namespace)

    # 2.2. [VÙNG 2.2]: <tabs> (Visual Tree Controls)
    tabs = ET.SubElement(ribbon, "tabs")

    def identity_attribs(node: RibbonNode) -> dict[str, str]:
        if node.node_type == "dialogBoxLauncher":
            return {}
        if "idMso" in node.attributes:
            return {"idMso": str(node.attributes["idMso"])}
        if "idQ" in node.attributes:
            return {"idQ": str(node.attributes["idQ"])}
        return {"id": str(node.node_id)}

    def static_label_allowed(node: RibbonNode) -> bool:
        # `label` and `getLabel` are mutually exclusive in the customUI schema.
        return bool(node.label) and "getLabel" not in node.attributes

    def serialize_control(node: RibbonNode, parent_elem: ET.Element) -> None:
        _append_comments(parent_elem, node.attributes.get("_leading_comments"))
        tag_name = node.node_type
        attribs = identity_attribs(node)

        if static_label_allowed(node) and tag_name not in ("separator", "menuSeparator"):
            attribs["label"] = node.label

        for k, v in node.attributes.items():
            if k not in ("idMso", "idQ") and not k.startswith("_") and v is not None and v != "":
                attribs[k] = str(v)

        elem = ET.SubElement(parent_elem, tag_name, attribs)
        for doc_snip in node.attributes.get("_documentation", ()):
            _append_preserved_block(elem, doc_snip, namespace)
        for child in node.children:
            serialize_control(child, elem)
        _append_comments(elem, node.attributes.get("_trailing_comments"))

    for tab_node in root_node.children:
        if tab_node.node_type != "tab":
            continue
        _append_comments(tabs, tab_node.attributes.get("_leading_comments"))
        tab_attribs = identity_attribs(tab_node)
        if static_label_allowed(tab_node) and "idMso" not in tab_node.attributes:
            tab_attribs["label"] = str(tab_node.label)

        _copy_clean_attribs(tab_node.attributes, tab_attribs, exclude=("idMso", "idQ"))
        tab_elem = ET.SubElement(tabs, "tab", tab_attribs)

        for grp_node in tab_node.children:
            if grp_node.node_type != "group":
                continue
            _append_comments(tab_elem, grp_node.attributes.get("_leading_comments"))
            grp_attribs = identity_attribs(grp_node)
            if static_label_allowed(grp_node):
                grp_attribs["label"] = str(grp_node.label)

            _copy_clean_attribs(grp_node.attributes, grp_attribs, exclude=("idMso", "idQ"))
            grp_elem = ET.SubElement(tab_elem, "group", grp_attribs)

            for ctrl_node in grp_node.children:
                serialize_control(ctrl_node, grp_elem)
            _append_comments(grp_elem, grp_node.attributes.get("_trailing_comments"))
        _append_comments(tab_elem, tab_node.attributes.get("_trailing_comments"))

    _append_comments(tabs, root_node.attributes.get("_trailing_comments"))

    # 2.3. [VÙNG 2.3]: <contextualTabs> (MUST follow <tabs> inside <ribbon>)
    _append_preserved_block(ribbon, pb.get("contextualTabs"), namespace)
    _append_comments(ribbon, pb.get("ribbon_trailing_comments"))

    # 3. [VÙNG 3]: <backstage> (MUST follow <ribbon>)
    _append_preserved_block(root, pb.get("backstage"), namespace)
    _append_comments(root, pb.get("customui_trailing_comments"))

    raw_xml = ET.tostring(root, encoding="utf-8")
    return format_xml_string(raw_xml)


def xml_to_model(xml_content: str) -> tuple[RibbonNode, list[str]]:
    """Decode raw Office RibbonX XML into a RibbonNode tree with block and comment preservation."""
    errors: list[str] = []
    root_node = RibbonNode("root", "customUI")

    try:
        xml_root = _parse_xml_with_comments(xml_content.strip())
    except Exception as e:
        errors.append(f"XML parse error: {str(e)}")
        return root_node, errors

    # 1. Capture customUI attributes (e.g. onLoad)
    for k, v in xml_root.attrib.items():
        if not k.startswith("{"):
            root_node.preserved_blocks["customui_attribs"][k] = str(v)
            root_node.attributes[k] = str(v)
    root_node.preserved_blocks["namespaces"] = _collect_prefixed_namespaces(xml_content.strip())

    # 2. Extract and preserve specialized schema compartments + comments
    seen_ribbon = False
    for child in xml_root:
        c_tag = strip_xml_namespace(child.tag)
        if c_tag == "__comment__":
            target_list = (
                root_node.preserved_blocks["customui_trailing_comments"]
                if seen_ribbon
                else root_node.preserved_blocks["customui_leading_comments"]
            )
            target_list.append(child.text or "")
        elif c_tag == "documentation":
            root_node.preserved_blocks["documentation"] = ET.tostring(
                child, encoding="utf-8"
            ).decode("utf-8")
        elif c_tag == "commands":
            root_node.preserved_blocks["commands"] = ET.tostring(child, encoding="utf-8").decode("utf-8")
        elif c_tag == "backstage":
            root_node.preserved_blocks["backstage"] = ET.tostring(child, encoding="utf-8").decode("utf-8")
        elif c_tag == "ribbon":
            seen_ribbon = True
            for rk, rv in child.attrib.items():
                if not rk.startswith("{"):
                    root_node.preserved_blocks["ribbon_attribs"][rk] = str(rv)
            seen_tabs_in_ribbon = False
            for r_child in child:
                rc_tag = strip_xml_namespace(r_child.tag)
                if rc_tag == "__comment__":
                    r_list = (
                        root_node.preserved_blocks["ribbon_trailing_comments"]
                        if seen_tabs_in_ribbon
                        else root_node.preserved_blocks["ribbon_leading_comments"]
                    )
                    r_list.append(r_child.text or "")
                elif rc_tag == "tabs":
                    seen_tabs_in_ribbon = True
                elif rc_tag == "qat":
                    root_node.preserved_blocks["qat"] = ET.tostring(r_child, encoding="utf-8").decode("utf-8")
                elif rc_tag == "contextualTabs":
                    root_node.preserved_blocks["contextualTabs"] = ET.tostring(r_child, encoding="utf-8").decode("utf-8")

    def parse_control_node(elem: ET.Element) -> RibbonNode:
        tag = strip_xml_namespace(elem.tag)
        attribs = dict(elem.attrib)
        node_id = attribs.pop("id", attribs.get("idMso", attribs.get("idQ", f"{tag}_{id(elem)}")))
        label = attribs.pop("label", "")

        node = RibbonNode(tag, node_id, label)
        node.attributes = attribs

        pending_comments: list[str] = []
        docs: list[str] = []
        for child in elem:
            c_tag = strip_xml_namespace(child.tag)
            if c_tag == "__comment__":
                pending_comments.append(child.text or "")
                continue
            if c_tag == "documentation":
                docs.append(ET.tostring(child, encoding="utf-8").decode("utf-8"))
                continue
            child_node = parse_control_node(child)
            if pending_comments:
                child_node.attributes["_leading_comments"] = list(pending_comments)
                pending_comments.clear()
            node.add_child(child_node)
        if docs:
            node.attributes["_documentation"] = docs
        if pending_comments:
            node.attributes["_trailing_comments"] = list(pending_comments)
        return node

    # Tabs inside preserved compartments (contextualTabs, backstage, ...) stay preserved only;
    # pulling them into the visual tree would duplicate them on the next serialization.
    excluded: set[int] = set()
    for el in xml_root.iter():
        if strip_xml_namespace(el.tag) in _NON_VISUAL_COMPARTMENTS:
            excluded.update(id(d) for d in el.iter())
    visual_elements = [el for el in xml_root.iter() if id(el) not in excluded]

    # Locate standard <tabs> element under <ribbon>
    tabs_parent = next(
        (el for el in visual_elements if strip_xml_namespace(el.tag) == "tabs"), None
    )

    tab_elements: list[ET.Element] = []
    tab_leading_map: dict[int, list[str]] = {}
    if tabs_parent is not None:
        pending_tab_comments: list[str] = []
        for t in tabs_parent:
            t_tag = strip_xml_namespace(t.tag)
            if t_tag == "__comment__":
                pending_tab_comments.append(t.text or "")
            elif t_tag == "tab":
                tab_elements.append(t)
                if pending_tab_comments:
                    tab_leading_map[id(t)] = list(pending_tab_comments)
                    pending_tab_comments.clear()
        if pending_tab_comments:
            root_node.attributes["_trailing_comments"] = list(pending_tab_comments)
    else:
        tab_elements = [el for el in visual_elements if strip_xml_namespace(el.tag) == "tab"]

    if not tab_elements:
        errors.append("No <tab> elements found in the XML document.")
        return root_node, errors

    for tab_el in tab_elements:
        tab_attribs = dict(tab_el.attrib)
        tab_id = tab_attribs.pop("id", tab_attribs.get("idMso", tab_attribs.get("idQ", f"tab_{id(tab_el)}")))
        tab_lbl = tab_attribs.pop("label", "")

        tab_node = RibbonNode("tab", tab_id, tab_lbl)
        tab_node.attributes = tab_attribs
        if id(tab_el) in tab_leading_map:
            tab_node.attributes["_leading_comments"] = tab_leading_map[id(tab_el)]
        root_node.add_child(tab_node)

        pending_grp_comments: list[str] = []
        for grp_el in tab_el:
            g_tag = strip_xml_namespace(grp_el.tag)
            if g_tag == "__comment__":
                pending_grp_comments.append(grp_el.text or "")
                continue
            if g_tag != "group":
                continue
            grp_attribs = dict(grp_el.attrib)
            grp_id = grp_attribs.pop("id", grp_attribs.get("idMso", grp_attribs.get("idQ", f"grp_{id(grp_el)}")))
            grp_lbl = grp_attribs.pop("label", "")

            grp_node = RibbonNode("group", grp_id, grp_lbl)
            grp_node.attributes = grp_attribs
            if pending_grp_comments:
                grp_node.attributes["_leading_comments"] = list(pending_grp_comments)
                pending_grp_comments.clear()
            tab_node.add_child(grp_node)

            pending_ctrl_comments: list[str] = []
            for ctrl_el in grp_el:
                c_tag = strip_xml_namespace(ctrl_el.tag)
                if c_tag == "__comment__":
                    pending_ctrl_comments.append(ctrl_el.text or "")
                    continue
                if c_tag == "documentation":
                    continue
                ctrl_node = parse_control_node(ctrl_el)
                if pending_ctrl_comments:
                    ctrl_node.attributes["_leading_comments"] = list(pending_ctrl_comments)
                    pending_ctrl_comments.clear()
                grp_node.add_child(ctrl_node)
            if pending_ctrl_comments:
                grp_node.attributes["_trailing_comments"] = list(pending_ctrl_comments)
        if pending_grp_comments:
            tab_node.attributes["_trailing_comments"] = list(pending_grp_comments)

    return root_node, errors
