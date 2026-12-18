"""
Bidirectional XML <-> RibbonNode conversion engine and formatting utilities
with lossless preservation of advanced customUI14 schema blocks.
"""

import xml.etree.ElementTree as ET

from ..constants import OFFICE_2007_NS, OFFICE_2010_NS
from ..models.ribbon_node import RibbonNode

_CUSTOMUI_NAMESPACES = (OFFICE_2007_NS, OFFICE_2010_NS)
# Compartments whose descendant <tab>/<tabs> elements are NOT part of the visual tree.
_NON_VISUAL_COMPARTMENTS = ("commands", "qat", "contextualTabs", "backstage")
_NO_LABEL_TAGS = ("separator", "menuSeparator", "splitButton", "box", "buttonGroup", "dialogBoxLauncher")
_XML_HEADER = '<?xml version="1.0" encoding="UTF-8"?>'


def strip_xml_namespace(tag: str) -> str:
    """Strip XML namespace URI prefix from an ElementTree tag name."""
    if not isinstance(tag, str):
        return "__comment__"
    return tag.split("}")[-1] if "}" in tag else tag


def _parse_xml_with_comments(xml_text: str) -> ET.Element:
    """Parse XML string into an ElementTree Element while retaining `<!-- ... -->` comments."""
    parser = ET.XMLParser(target=ET.TreeBuilder(insert_comments=True))
    return ET.fromstring(xml_text, parser=parser)


def _collect_all_namespaces(xml_content: str) -> tuple[str, dict[str, str]]:
    """Return `(default_ns, prefixed_ns_map)` declared in `xml_content`."""
    default_ns = ""
    prefixed: dict[str, str] = {}
    parser = ET.XMLPullParser(events=("start-ns",))
    try:
        parser.feed(xml_content)
        parser.close()
    except ET.ParseError:
        pass
    for _event, (prefix, uri) in parser.read_events():
        if not prefix and not default_ns:
            default_ns = uri
        elif prefix:
            prefixed.setdefault(prefix, uri)
    return default_ns, prefixed


def _collect_prefixed_namespaces(xml_content: str) -> dict[str, str]:
    """Return `prefix -> uri` declarations (e.g. `xmlns:x` used by idQ) that ElementTree drops."""
    _default_ns, prefixed = _collect_all_namespaces(xml_content)
    return {p: u for p, u in prefixed.items() if u not in _CUSTOMUI_NAMESPACES}


def _retarget_customui_namespace(elem: ET.Element, namespace: str) -> None:
    """Move elements from any customUI schema namespace (e.g. Office 2007) into `namespace`."""
    for el in elem.iter():
        if isinstance(el.tag, str) and el.tag.startswith("{"):
            uri, local = el.tag[1:].split("}", 1)
            if uri in _CUSTOMUI_NAMESPACES and uri != namespace:
                el.tag = f"{{{namespace}}}{local}"


def format_xml_string(xml_input: str | bytes) -> str:
    """Pretty-print XML with 4-space indentation, preserving comments and namespaces."""
    text = xml_input.decode("utf-8-sig") if isinstance(xml_input, bytes) else xml_input.lstrip("\ufeff")
    root = _parse_xml_with_comments(text)
    default_ns, prefixed = _collect_all_namespaces(text)
    if default_ns:
        ET.register_namespace("", default_ns)
    used_uris: set[str] = set()
    for el in root.iter():
        if isinstance(el.tag, str) and el.tag.startswith("{"):
            used_uris.add(el.tag[1:].split("}", 1)[0])
        for k in el.attrib:
            if k.startswith("{"):
                used_uris.add(k[1:].split("}", 1)[0])
    for prefix, uri in prefixed.items():
        if uri in used_uris:
            ET.register_namespace(prefix, uri)
        else:
            root.set(f"xmlns:{prefix}", uri)
    ET.indent(root, space="    ")
    return f"{_XML_HEADER}\n{ET.tostring(root, encoding='unicode')}"


def _append_preserved_block(
    parent_elem: ET.Element, xml_snippet: str | None, namespace: str
) -> None:
    """Parse and append a preserved XML block string to a parent element."""
    if not xml_snippet:
        return
    try:
        block = _parse_xml_with_comments(xml_snippet)
    except ET.ParseError as exc:
        raise ValueError(f"Corrupt preserved XML block: {exc}") from exc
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

    # 2.2. [VÙNG 2.2]: <tabs> (Visual Tree Controls — customUI14.xsd requires >= 1 <tab>)
    tab_nodes = [n for n in root_node.children if n.node_type == "tab"]

    def identity_attribs(node: RibbonNode) -> dict[str, str]:
        if node.node_type == "dialogBoxLauncher":
            return {}
        if "idMso" in node.attributes:
            return {"idMso": str(node.attributes["idMso"])}
        if "idQ" in node.attributes:
            return {"idQ": str(node.attributes["idQ"])}
        return {"id": str(node.node_id)}

    def static_label_allowed(node: RibbonNode, parent_type: str = "") -> bool:
        # `label` is forbidden with `getLabel`, on built-in `idMso` nodes, on non-label tags,
        # and on a <menu> child of <splitButton>.
        if not node.label or "getLabel" in node.attributes or "idMso" in node.attributes:
            return False
        if node.node_type in _NO_LABEL_TAGS:
            return False
        if node.node_type == "menu" and parent_type == "splitButton":
            return False
        return True

    def serialize_control(node: RibbonNode, parent_elem: ET.Element, parent_type: str) -> None:
        _append_comments(parent_elem, node.attributes.get("_leading_comments"))
        tag_name = node.node_type
        attribs = identity_attribs(node)

        if static_label_allowed(node, parent_type):
            attribs["label"] = node.label

        for k, v in node.attributes.items():
            if (
                k not in ("idMso", "idQ", "label")
                and not k.startswith("{")
                and not k.startswith("_")
                and v is not None
                and v != ""
            ):
                attribs[k] = str(v)

        elem = ET.SubElement(parent_elem, tag_name, attribs)
        for doc_snip in node.attributes.get("_documentation", ()):
            _append_preserved_block(elem, doc_snip, namespace)
        for child in node.children:
            serialize_control(child, elem, tag_name)
        _append_comments(elem, node.attributes.get("_trailing_comments"))

    if tab_nodes:
        tabs = ET.SubElement(ribbon, "tabs")
        for tab_node in tab_nodes:
            _append_comments(tabs, tab_node.attributes.get("_leading_comments"))
            tab_attribs = identity_attribs(tab_node)
            if static_label_allowed(tab_node, "tabs"):
                tab_attribs["label"] = str(tab_node.label)

            _copy_clean_attribs(tab_node.attributes, tab_attribs, exclude=("idMso", "idQ"))
            tab_elem = ET.SubElement(tabs, "tab", tab_attribs)
            for doc_snip in tab_node.attributes.get("_documentation", ()):
                _append_preserved_block(tab_elem, doc_snip, namespace)

            for grp_node in tab_node.children:
                if grp_node.node_type != "group":
                    continue
                _append_comments(tab_elem, grp_node.attributes.get("_leading_comments"))
                grp_attribs = identity_attribs(grp_node)
                if static_label_allowed(grp_node, "tab"):
                    grp_attribs["label"] = str(grp_node.label)

                _copy_clean_attribs(grp_node.attributes, grp_attribs, exclude=("idMso", "idQ"))
                grp_elem = ET.SubElement(tab_elem, "group", grp_attribs)
                for doc_snip in grp_node.attributes.get("_documentation", ()):
                    _append_preserved_block(grp_elem, doc_snip, namespace)

                for ctrl_node in grp_node.children:
                    serialize_control(ctrl_node, grp_elem, "group")
                _append_comments(grp_elem, grp_node.attributes.get("_trailing_comments"))
            _append_comments(tab_elem, tab_node.attributes.get("_trailing_comments"))

        _append_comments(tabs, root_node.attributes.get("_trailing_comments"))

    # 2.3. [VÙNG 2.3]: <contextualTabs> (MUST follow <tabs> inside <ribbon>)
    _append_preserved_block(ribbon, pb.get("contextualTabs"), namespace)
    _append_comments(ribbon, pb.get("ribbon_trailing_comments"))

    # 3. [VÙNG 3]: <backstage> (MUST follow <ribbon>)
    _append_preserved_block(root, pb.get("backstage"), namespace)
    _append_comments(root, pb.get("customui_trailing_comments"))

    # Re-declare prefixes such as `xmlns:x` referenced by idQ="x:..." values without duplicating active URIs.
    prefixed_ns = pb.get("namespaces")
    if prefixed_ns:
        used_uris: set[str] = set()
        for el in root.iter():
            if isinstance(el.tag, str) and el.tag.startswith("{"):
                used_uris.add(el.tag[1:].split("}", 1)[0])
            for k in el.attrib:
                if k.startswith("{"):
                    used_uris.add(k[1:].split("}", 1)[0])
        for prefix, uri in prefixed_ns.items():
            if uri in used_uris:
                ET.register_namespace(prefix, uri)
            else:
                root.set(f"xmlns:{prefix}", uri)

    ET.indent(root, space="    ")
    return f"{_XML_HEADER}\n{ET.tostring(root, encoding='unicode')}"


def xml_to_model(xml_content: str) -> tuple[RibbonNode, list[str]]:
    """Decode raw Office RibbonX XML into a RibbonNode tree with block and comment preservation."""
    errors: list[str] = []
    root_node = RibbonNode("root", "customUI")

    stripped = (xml_content or "").lstrip("\ufeff").strip()
    try:
        xml_root = _parse_xml_with_comments(stripped)
    except Exception as e:
        errors.append(f"XML parse error: {str(e)}")
        return root_node, errors

    root_tag = strip_xml_namespace(xml_root.tag)
    if root_tag != "customUI":
        errors.append(f"Root element must be <customUI>, found <{root_tag}>.")
        return root_node, errors

    # 1. Capture customUI attributes (e.g. onLoad)
    for k, v in xml_root.attrib.items():
        if not k.startswith("{"):
            root_node.preserved_blocks["customui_attribs"][k] = str(v)
            root_node.attributes[k] = str(v)
    root_node.preserved_blocks["namespaces"] = (
        _collect_prefixed_namespaces(stripped) if "xmlns:" in stripped else {}
    )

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
    def visual_elements(elem: ET.Element):
        if strip_xml_namespace(elem.tag) in _NON_VISUAL_COMPARTMENTS:
            return
        yield elem
        for child in elem:
            yield from visual_elements(child)

    # Locate standard <tabs> element under <ribbon>
    tabs_parent = next(
        (el for el in visual_elements(xml_root) if strip_xml_namespace(el.tag) == "tabs"), None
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
        tab_elements = [
            el for el in visual_elements(xml_root) if strip_xml_namespace(el.tag) == "tab"
        ]

    if not tab_elements:
        has_other_customui = bool(
            root_node.active_preserved_tags()
            or root_node.preserved_blocks.get("ribbon_attribs")
            or root_node.attributes.get("onLoad")
            or root_node.preserved_blocks.get("documentation")
        )
        if not has_other_customui:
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
        tab_docs: list[str] = []
        for grp_el in tab_el:
            g_tag = strip_xml_namespace(grp_el.tag)
            if g_tag == "__comment__":
                pending_grp_comments.append(grp_el.text or "")
                continue
            if g_tag == "documentation":
                tab_docs.append(ET.tostring(grp_el, encoding="utf-8").decode("utf-8"))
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
            grp_docs: list[str] = []
            for ctrl_el in grp_el:
                c_tag = strip_xml_namespace(ctrl_el.tag)
                if c_tag == "__comment__":
                    pending_ctrl_comments.append(ctrl_el.text or "")
                    continue
                if c_tag == "documentation":
                    grp_docs.append(ET.tostring(ctrl_el, encoding="utf-8").decode("utf-8"))
                    continue
                ctrl_node = parse_control_node(ctrl_el)
                if pending_ctrl_comments:
                    ctrl_node.attributes["_leading_comments"] = list(pending_ctrl_comments)
                    pending_ctrl_comments.clear()
                grp_node.add_child(ctrl_node)
            if grp_docs:
                grp_node.attributes["_documentation"] = grp_docs
            if pending_ctrl_comments:
                grp_node.attributes["_trailing_comments"] = list(pending_ctrl_comments)
        if tab_docs:
            tab_node.attributes["_documentation"] = tab_docs
        if pending_grp_comments:
            tab_node.attributes["_trailing_comments"] = list(pending_grp_comments)

    return root_node, errors
