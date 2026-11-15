"""Data model package for Office Ribbon hierarchy representation."""

from .ribbon_node import (
    ID_PREFIXES,
    MACRO_CONTROL_TYPES,
    NODE_TITLES,
    RE_NODE_ID,
    RibbonNode,
    derive_node_id,
    id_core_from_label,
    macro_attr_key,
    node_title,
    safe_xml_id,
)

__all__ = [
    "ID_PREFIXES",
    "MACRO_CONTROL_TYPES",
    "NODE_TITLES",
    "RE_NODE_ID",
    "RibbonNode",
    "derive_node_id",
    "id_core_from_label",
    "macro_attr_key",
    "node_title",
    "safe_xml_id",
]
