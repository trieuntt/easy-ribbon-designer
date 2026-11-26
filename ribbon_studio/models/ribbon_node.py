"""
Hierarchical Ribbon UI data model (`RibbonNode`) and ID normalization helpers.
"""

import re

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


# ID prefix per node type for IDs generated from a label (`btn_RunReport`).
ID_PREFIXES = {
    "tab": "tab_",
    "group": "grp_",
    "button": "btn_",
    "dropDown": "dd_",
    "editBox": "eb_",
    "checkBox": "chk_",
    "toggleButton": "tgl_",
    "menu": "mnu_",
    "splitButton": "spl_",
    "item": "it_",
}
# Display name of each node type in dialogs and messages ("Tab Label", "Added Button ...").
NODE_TITLES = {
    "tab": "Tab",
    "group": "Group",
    "button": "Button",
    "dropDown": "DropDown",
    "editBox": "EditBox",
    "separator": "Separator",
    "menu": "Menu",
    "checkBox": "CheckBox",
    "toggleButton": "ToggleButton",
    "splitButton": "SplitButton",
    "item": "Item",
}


def node_title(node_type: str) -> str:
    return NODE_TITLES.get(node_type, node_type)


MACRO_CONTROL_TYPES = (
    "button",
    "checkBox",
    "toggleButton",
    "dropDown",
    "editBox",
)


def macro_attr_key(node_type: str) -> str:
    """Ribbon attribute holding the macro name for a control type."""
    return "onChange" if node_type == "editBox" else "onAction"


# IDs the studio accepts: letters, digits and '_' (a valid XML NCName), not starting with a digit.
RE_NODE_ID = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")


def id_core_from_label(label: str) -> str:
    """PascalCase ASCII words of a label: 'Xuất báo cáo' -> 'XuatBaoCao' ('' when none)."""
    words = re.split(r"[^A-Za-z0-9]+", (label or "").translate(_VI_TRANS))
    return "".join(w[:1].upper() + w[1:] for w in words if w)


def derive_node_id(node_type: str, label: str, used: set[str]) -> str:
    """`<type prefix><PascalCase label>`, made unique with _2, _3...; '' when the label has no letters/digits."""
    core = id_core_from_label(label)
    if not core:
        return ""
    base = ID_PREFIXES.get(node_type, f"{node_type}_") + core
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
        self.preserved_blocks: dict = {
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

    def clone(self, used_ids: set[str] | None = None) -> "RibbonNode":
        """Deep-copy this node and its subtree, assigning unique XML IDs when `used_ids` is provided."""
        import copy

        if used_ids is not None and "idMso" not in self.attributes and "idQ" not in self.attributes:
            if self.node_type in ("separator", "menuSeparator"):
                base = "sep"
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
        copied.attributes = copy.deepcopy(self.attributes)
        copied.preserved_blocks = copy.deepcopy(self.preserved_blocks)
        for child in self.children:
            copied.add_child(child.clone(used_ids))
        return copied

    def add_child(self, child: "RibbonNode", index: int | None = None) -> None:
        child.parent = self
        if index is None or index >= len(self.children):
            self.children.append(child)
        else:
            self.children.insert(index, child)

    def remove_child(self, child: "RibbonNode") -> None:
        if child in self.children:
            self.children.remove(child)
            child.parent = None

    def active_preserved_tags(self) -> list[str]:
        """Return XML tag names for preserved advanced blocks present on this node."""
        pb = getattr(self, "preserved_blocks", {})
        return [tag for key, tag in _PRESERVED_BLOCK_LABELS if pb.get(key)]

    def display_text(self) -> str:
        if self.node_type == "tab" and "idMso" in self.attributes:
            return f"Tab: {self.label or self.attributes['idMso']} [built-in]"
        if self.node_type in ("tab", "group"):
            kind = "Tab" if self.node_type == "tab" else "Group"
            text = f"{kind}: {self.label or self.node_id}"
            if self.attributes.get("insertAfterMso"):
                text += f" (After {self.attributes['insertAfterMso']})"
            elif self.attributes.get("insertBeforeMso"):
                text += f" (Before {self.attributes['insertBeforeMso']})"
            return text

        prefixes = {
            "group": "Group: ",
            "button": "Button: ",
            "separator": "Separator",
            "menuSeparator": "Separator",
            "menu": "Menu: ",
            "dropDown": "DropDown: ",
            "editBox": "EditBox: ",
            "item": "Item: ",
            "checkBox": "CheckBox: ",
            "toggleButton": "Toggle: ",
            "splitButton": "SplitButton: ",
            "box": "Box: ",
            "gallery": "Gallery: ",
            "dialogBoxLauncher": "Launcher",
        }
        prefix = prefixes.get(self.node_type, f"{self.node_type}: ")
        if self.node_type in ("separator", "menuSeparator", "dialogBoxLauncher"):
            return prefix
        return f"{prefix}{self.label or self.node_id}"

    def tooltip_summary(self) -> str:
        """Detailed multi-line summary of node attributes for hover cards."""
        lines = [self.display_text()]
        if "idMso" in self.attributes:
            lines.append(f"• Office Built-in ID (idMso): {self.attributes['idMso']}")
        else:
            lines.append(f"• Unique XML ID: {self.node_id}")

        macro = self.attributes.get("onAction") or self.attributes.get("onChange")
        if macro:
            lines.append(f"• Callback Macro: {macro}()")

        dyn_pairs = [
            f"{k}={self.attributes[k]}()"
            for k in ("getEnabled", "getVisible", "getLabel", "getPressed", "getImage", "getSupertip")
            if self.attributes.get(k)
        ]
        if dyn_pairs:
            lines.append(f"• Dynamic Callbacks: {', '.join(dyn_pairs)}")

        custom_img = self.attributes.get("image")
        if custom_img:
            lines.append(f"• Custom PNG Icon: images/{custom_img}.png")
        else:
            icon = self.attributes.get("imageMso")
            if icon:
                lines.append(f"• Preset Icon (imageMso): {icon}")

        size = self.attributes.get("size")
        if size:
            lines.append(f"• Size: {size.capitalize()}")

        sl = self.attributes.get("showLabel")
        si = self.attributes.get("showImage")
        if sl or si:
            lines.append(f"• Display: Label={sl or 'true'} | Icon={si or 'true'}")

        tip = self.attributes.get("supertip")
        if tip:
            lines.append(f'• Tooltip: "{tip}"')

        if self.node_type == "dropDown":
            lines.append(f"• Dropdown Items: {len(self.children)} item(s)")
        elif self.node_type == "group":
            lines.append(f"• Contains: {len(self.children)} control(s)")
        elif self.node_type == "tab":
            lines.append(f"• Contains: {len(self.children)} group(s)")
        elif self.children:
            lines.append(f"• Sub-items: {len(self.children)} item(s)")

        return "\n".join(lines)
