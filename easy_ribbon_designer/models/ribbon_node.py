"""
Hierarchical Ribbon UI data model (`RibbonNode`) and ID normalization helpers.
"""

import re
from copy import deepcopy

from ..constants import RE_ALPHANUMERIC

_VI_SRC = (
    "ÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚÝàáâãèéêìíòóôõùúýĂăĐđĨĩŨũƠơƯư"
    "ẠạẢảẤấẦầẨẩẪẫẬậẮắẰằẲẳẴẵẶặẸẹẺẻẼẽẾếỀềỂểỄễỆệỈỉỊị"
    "ỌọỎỏỐốỒồỔổỖỗỘộỚớỜờỞởỠỡỢợỤụỦủỨứỪừỬửỮữỰựỴỵỶỷỸỹ"
)
_VI_DST = (
    "AAAAEEEIIOOOOUUYaaaaeeeiioooouuyAaDdIiUuOoUu"
    "AaAaAaAaAaAaAaAaAaAaAaAaEeEeEeEeEeEeEeEeIiIi"
    "OoOoOoOoOoOoOoOoOoOoOoOoUuUuUuUuUuUuUuYyYyYy"
)
_VI_TRANS = str.maketrans(_VI_SRC, _VI_DST)

_PRESERVED_BLOCK_LABELS = (
    ("commands", "<commands>"),
    ("qat", "<qat>"),
    ("contextualTabs", "<contextualTabs>"),
    ("backstage", "<backstage>"),
)

ID_PREFIXES = {
    "tab": "tab_",
    "group": "grp_",
    "button": "btn_",
    "dropDown": "dd_",
    "comboBox": "cbo_",
    "editBox": "eb_",
    "checkBox": "chk_",
    "toggleButton": "tgl_",
    "menu": "mnu_",
    "splitButton": "spl_",
    "item": "it_",
    "separator": "sep_",
    "menuSeparator": "msep_",
}

NODE_TITLES = {
    "root": "Ribbon",
    "tab": "Tab",
    "group": "Group",
    "button": "Button",
    "dropDown": "DropDown",
    "comboBox": "ComboBox",
    "editBox": "EditBox",
    "separator": "Separator",
    "menuSeparator": "MenuSeparator",
    "menu": "Menu",
    "checkBox": "CheckBox",
    "toggleButton": "ToggleButton",
    "splitButton": "SplitButton",
    "item": "Item",
    "box": "Box",
    "buttonGroup": "ButtonGroup",
    "gallery": "Gallery",
    "labelControl": "Label",
    "dynamicMenu": "DynamicMenu",
    "dialogBoxLauncher": "Launcher",
}

MACRO_CONTROL_TYPES = (
    "button",
    "checkBox",
    "toggleButton",
    "dropDown",
    "comboBox",
    "editBox",
    "gallery",
)

RE_NODE_ID = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")
_RE_NON_ALNUM = re.compile(r"[^A-Za-z0-9]+")


def safe_xml_id(text: str, prefix: str = "id", suffix: str = "") -> str:
    """Generate a valid XML NCName identifier from arbitrary display text."""
    if not text or text.strip() == "":
        return f"{prefix}Item{suffix}"

    normalized = text.translate(_VI_TRANS)
    cleaned = RE_ALPHANUMERIC.sub("", normalized)

    if cleaned and cleaned[0].isdigit():
        cleaned = prefix + cleaned

    result = cleaned if cleaned else prefix
    return f"{result}{suffix}"


def node_title(node_type: str) -> str:
    return NODE_TITLES.get(node_type, node_type)


def macro_attr_key(node_type: str) -> str:
    """Ribbon attribute holding the primary macro name for a control type."""
    return "onChange" if node_type in ("editBox", "comboBox") else "onAction"


def id_core_from_label(label: str) -> str:
    """PascalCase ASCII words of a label: 'Xuất báo cáo' -> 'XuatBaoCao' ('' when none)."""
    words = _RE_NON_ALNUM.split((label or "").translate(_VI_TRANS))
    return "".join(w[:1].upper() + w[1:] for w in words if w)


def _strip_type_prefix(raw: str, prefix: str, node_type: str) -> str:
    low = raw.lower()
    for p in (prefix, f"{node_type}_"):
        pl = p.lower()
        if low.startswith(pl):
            return raw[len(p):]
        stem = pl.rstrip("_")
        if (
            stem
            and low.startswith(stem)
            and len(raw) > len(stem)
            and (raw[len(stem)].isupper() or raw[len(stem)].isdigit())
        ):
            return raw[len(stem):]
    return raw


def derive_node_id(node_type: str, label: str, used: set[str]) -> str:
    """`<type prefix><PascalCase label>`, made unique with _2, _3...; '' when empty."""
    prefix = ID_PREFIXES.get(node_type, f"{node_type}_")
    raw = _strip_type_prefix((label or "").strip(), prefix, node_type)
    core = id_core_from_label(raw)
    if not core:
        return ""
    base = prefix + core
    candidate, n = base, 2
    while candidate in used:
        candidate, n = f"{base}_{n}", n + 1
    return candidate


class RibbonNode:
    """Hierarchical node representing an element in the Office Ribbon tree."""

    def __init__(self, node_type: str, node_id: str = "", label: str = ""):
        self.node_type = node_type
        self.node_id = node_id or f"{node_type}_{id(self)}"
        self.label = label
        self.attributes: dict = {}
        self.children: list["RibbonNode"] = []
        self.parent: "RibbonNode | None" = None
        self.preserved_blocks: dict = (
            {
                "commands": None,
                "ribbon_attribs": {},
                "qat": None,
                "contextualTabs": None,
                "backstage": None,
                "customui_attribs": {},
                "namespaces": {},
                "customui_leading_comments": [],
                "customui_trailing_comments": [],
                "ribbon_leading_comments": [],
                "ribbon_trailing_comments": [],
                "documentation": None,
            }
            if node_type == "root"
            else {}
        )

    def clone(self, used_ids: set[str] | None = None) -> "RibbonNode":
        """Deep-copy this node and its subtree, assigning unique XML IDs when `used_ids` is given."""
        if used_ids is not None and "idMso" not in self.attributes and "idQ" not in self.attributes:
            if self.node_type in ("separator", "menuSeparator"):
                base = "sep" if self.node_type == "separator" else "msep"
                idx = 1
                new_id = f"{base}_{idx}"
                while new_id in used_ids:
                    idx += 1
                    new_id = f"{base}_{idx}"
            else:
                new_id = derive_node_id(self.node_type, self.label or self.node_id, used_ids)
                if not new_id:
                    base = self.node_id
                    idx = 2
                    new_id = f"{base}_{idx}"
                    while new_id in used_ids:
                        idx += 1
                        new_id = f"{base}_{idx}"
            used_ids.add(new_id)
        else:
            new_id = self.node_id

        copied = RibbonNode(self.node_type, new_id, self.label)
        if self.attributes:
            copied.attributes = deepcopy(self.attributes)
        if self.preserved_blocks:
            copied.preserved_blocks = deepcopy(self.preserved_blocks)
        for child in self.children:
            copied.add_child(child.clone(used_ids))
        return copied

    def add_child(self, child: "RibbonNode", index: int | None = None) -> None:
        # Check before detaching anything so a rejected move leaves the tree intact.
        if child is self:
            raise ValueError("A node cannot be added beneath itself or its descendants.")
        if child.children:
            ancestor = self.parent
            while ancestor is not None:
                if ancestor is child:
                    raise ValueError("A node cannot be added beneath itself or its descendants.")
                ancestor = ancestor.parent
        if child.parent is not None:
            if child.parent is self and child in self.children:
                old_idx = self.children.index(child)
                self.children.pop(old_idx)
                if index is not None and index > old_idx:
                    index -= 1
            else:
                child.parent.remove_child(child)
        child.parent = self
        if index is None or index >= len(self.children):
            self.children.append(child)
        else:
            self.children.insert(max(0, index), child)

    def remove_child(self, child: "RibbonNode") -> None:
        if child in self.children:
            self.children.remove(child)
            child.parent = None

    def active_preserved_tags(self) -> list[str]:
        """Return XML tag names for preserved advanced blocks present on this node."""
        pb = getattr(self, "preserved_blocks", {})
        return [tag for key, tag in _PRESERVED_BLOCK_LABELS if pb.get(key)]

    def display_path(self) -> str:
        """Breadcrumb shared by the property and event headers."""
        crumbs = []
        node = self
        while node is not None and node.node_type != "root":
            crumbs.append(node.label or node.attributes.get("idMso") or node.node_id)
            node = node.parent
        return " › ".join(reversed(crumbs)) or self.display_text()

    def display_text(self) -> str:
        """Compact label rendered in the primary column of the structure Treeview."""
        if self.node_type == "root":
            return "Ribbon (customUI)"
        if self.node_type == "tab" and "idMso" in self.attributes:
            return f"Tab: {self.label or self.attributes['idMso']} [built-in]"
        if self.node_type in ("separator", "menuSeparator"):
            title = self.attributes.get("title")
            prefix = node_title(self.node_type)
            line = "───────────────────"
            return f"{prefix}: {title} {line}" if title else f"{prefix}: {line}"
        if self.node_type == "dialogBoxLauncher":
            return "Launcher"
        prefix = node_title(self.node_type)
        name = self.label or self.attributes.get("idMso") or self.node_id
        return f"{prefix}: {name}"

    def tree_macro(self) -> str:
        """Primary callback name shown in the Treeview's Callback column."""
        if self.node_type == "root":
            return (
                self.attributes.get("onLoad")
                or self.preserved_blocks.get("customui_attribs", {}).get("onLoad")
                or ""
            )
        if self.node_type == "dynamicMenu":
            return self.attributes.get("getContent") or ""
        return self.attributes.get("onAction") or self.attributes.get("onChange") or ""
