"""
Live Preview layout engine: parse customUI XML text and lay the Ribbon out with the
RibbonX rules Office applies, so the preview shows what the XML (the file content) does.

Rules applied (customUI 2009/07 + 2006/01 schemas):
- <ribbon startFromScratch="true"> hides the host's built-in tabs (a built-in tab comes back
  only with visible="true").
- <tab idMso> / <group idMso> refer to built-in items: they are modified (visible, new groups),
  never re-created. <tab id|idQ> / <group id|idQ> are custom and are appended at the end unless
  insertAfterMso / insertBeforeMso / insertAfterQ / insertBeforeQ place them.
- Group layout: a large-capable control (button, toggleButton, splitButton, menu, dynamicMenu,
  gallery) with size="large" takes a whole column; other controls stack in columns of up to
  3 rows; <separator> ends a column; <box boxStyle="horizontal"> is one row,
  <box boxStyle="vertical"> is one column; <buttonGroup> is one row of joined buttons.
- visible="false" removes an element; enabled="false" greys it; showLabel / showImage hide parts;
  get* callbacks (getLabel, getImage, getVisible...) are dynamic and shown as such.
- Image: image="customId" (customUI/images), imageMso="Name", or the idMso of a built-in control.
- <dialogBoxLauncher> adds the launcher arrow to its group; <qat>, <contextualTabs>,
  <commands> and <backstage> are reported separately.
"""

from dataclasses import dataclass, field
import xml.etree.ElementTree as ET

from ..constants import COMMON_BUILTIN_TABS, EXCEL_BUILTIN_RIBBON

LARGE_CAPABLE = ("button", "toggleButton", "splitButton", "menu", "dynamicMenu", "gallery")
ROWS_PER_COLUMN = 3


def _local(tag) -> str:
    return tag.split("}")[-1] if isinstance(tag, str) and "}" in tag else str(tag)


@dataclass
class PvControl:
    tag: str
    key: str  # id, idQ or idMso
    builtin: bool  # identified by idMso
    label: str
    label_dynamic: str  # getLabel callback name ("" when static)
    attrs: dict[str, str]
    size: str = "normal"  # "large" | "normal"
    show_label: bool = True
    show_image: bool = True
    enabled: bool = True
    image: tuple[str, str] | None = None  # ("custom"|"mso"|"dynamic", name)
    children: list["PvControl"] = field(default_factory=list)


@dataclass
class PvRow:
    kind: str  # "control" | "box" | "buttonGroup"
    items: list[PvControl]


@dataclass
class PvColumn:
    kind: str  # "large" | "stack" | "vbox" | "separator"
    rows: list[PvRow] = field(default_factory=list)
    key: str = ""  # separator / vertical box id (for click-to-select)


@dataclass
class PvGroup:
    key: str
    label: str
    builtin: bool
    columns: list[PvColumn] = field(default_factory=list)
    launcher: PvControl | None = None
    attrs: dict[str, str] = field(default_factory=dict)
    label_dynamic: str = ""


@dataclass
class PvTab:
    key: str
    label: str
    builtin: bool
    groups: list[PvGroup] = field(default_factory=list)
    contextual_set: str = ""  # tabSet idMso for contextual tabs
    attrs: dict[str, str] = field(default_factory=dict)
    label_dynamic: str = ""
    visible: bool = True


@dataclass
class PvRibbon:
    tabs: list[PvTab] = field(default_factory=list)
    qat: list[PvControl] = field(default_factory=list)
    start_from_scratch: bool = False
    commands: list[tuple[str, str]] = field(default_factory=list)  # (idMso, onAction/enabled)
    has_backstage: bool = False
    errors: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)


def _is_false(val: str | None) -> bool:
    return (val or "").strip().lower() in ("false", "0")


def _is_true(val: str | None) -> bool:
    return (val or "").strip().lower() in ("true", "1")


def _identity(attrs: dict[str, str]) -> tuple[str, bool]:
    if attrs.get("id"):
        return attrs["id"], False
    if attrs.get("idQ"):
        return attrs["idQ"], False
    if attrs.get("idMso"):
        return attrs["idMso"], True
    return "", False


def _parse_control(elem: ET.Element, in_button_group: bool = False) -> PvControl | None:
    attrs = {k: v for k, v in elem.attrib.items() if not k.startswith("{")}
    if _is_false(attrs.get("visible")):
        return None
    tag = _local(elem.tag)
    key, builtin = _identity(attrs)
    label = attrs.get("label", "")
    label_dynamic = attrs.get("getLabel", "")
    if builtin and not label and not label_dynamic:
        label = key  # Office shows the built-in control's own caption
    size = "normal"
    if tag in LARGE_CAPABLE and attrs.get("size", "").lower() == "large":
        size = "large"
    # Controls inside a buttonGroup show their image only unless showLabel="true".
    show_label_default = not in_button_group
    show_label = _is_true(attrs["showLabel"]) if "showLabel" in attrs else show_label_default
    if attrs.get("image"):
        image = ("custom", attrs["image"])
    elif attrs.get("imageMso"):
        image = ("mso", attrs["imageMso"])
    elif attrs.get("getImage"):
        image = ("dynamic", attrs["getImage"])
    elif builtin:
        image = ("mso", key)
    else:
        image = None
    ctrl = PvControl(
        tag=tag,
        key=key,
        builtin=builtin,
        label=label,
        label_dynamic=label_dynamic,
        attrs=attrs,
        size=size,
        show_label=show_label,
        show_image=not _is_false(attrs.get("showImage")),
        enabled=not _is_false(attrs.get("enabled")),
        image=image,
    )
    for child in elem:
        sub = _parse_control(child, in_button_group=tag == "buttonGroup")
        if sub is not None:
            ctrl.children.append(sub)
    if tag == "splitButton":
        # A splitButton shows the label and image of its inner button / toggleButton.
        inner = next((c for c in ctrl.children if c.tag in ("button", "toggleButton")), None)
        if inner is not None:
            if not ctrl.label and not ctrl.label_dynamic:
                ctrl.label, ctrl.label_dynamic = inner.label, inner.label_dynamic
            if ctrl.image is None:
                ctrl.image = inner.image
    return ctrl


def layout_group_controls(controls: list[PvControl]) -> list[PvColumn]:
    """Arrange a group's controls into Office columns (large / stacks of 3 / separators)."""
    columns: list[PvColumn] = []
    stack: list[PvRow] = []

    def flush() -> None:
        nonlocal stack
        if stack:
            columns.append(PvColumn("stack", stack))
            stack = []

    for ctrl in controls:
        if ctrl.tag == "separator":
            flush()
            columns.append(PvColumn("separator", key=ctrl.key))
            continue
        if ctrl.tag == "box" and ctrl.attrs.get("boxStyle", "horizontal") == "vertical":
            flush()
            columns.append(
                PvColumn("vbox", [PvRow("control", [c]) for c in ctrl.children], key=ctrl.key)
            )
            continue
        if ctrl.size == "large":
            flush()
            columns.append(PvColumn("large", [PvRow("control", [ctrl])]))
            continue
        if ctrl.tag == "box":
            row = PvRow("box", ctrl.children)
        elif ctrl.tag == "buttonGroup":
            row = PvRow("buttonGroup", ctrl.children)
        else:
            row = PvRow("control", [ctrl])
        stack.append(row)
        if len(stack) == ROWS_PER_COLUMN:
            flush()
    flush()
    return columns


def _builtin_data(host: str) -> list[tuple[str, str, list[tuple[str, str]], bool]]:
    return EXCEL_BUILTIN_RIBBON if host == "excel" else []


def builtin_tab_choices(host: str) -> list[tuple[str, str, list[tuple[str, str]]]]:
    """Built-in tabs offered for `host`: `(tab idMso, label, [(group idMso, label)])`."""
    if host == "excel":
        return [(tab, label, list(groups)) for tab, label, groups, _shown in EXCEL_BUILTIN_RIBBON]
    return [(tab, label, []) for tab, label in COMMON_BUILTIN_TABS]


def _builtin_group_label(group_id: str, host: str) -> str:
    for _tab, _label, groups, _shown in _builtin_data(host):
        for gid, glabel in groups:
            if gid == group_id:
                return glabel
    return group_id


def _place(items: list, new_item, attrs: dict[str, str], notes: list[str], what: str) -> None:
    """Insert `new_item` per insertAfterMso / insertBeforeMso / insertAfterQ / insertBeforeQ."""
    for attr, after in (
        ("insertAfterMso", True),
        ("insertBeforeMso", False),
        ("insertAfterQ", True),
        ("insertBeforeQ", False),
    ):
        target = attrs.get(attr)
        if not target:
            continue
        ref = target.split(":")[-1] if attr.endswith("Q") else target
        idx = next((i for i, it in enumerate(items) if it.key in (target, ref)), None)
        if idx is None:
            notes.append(f"{what}: {attr}='{target}' not found - placed at the end.")
            break
        items.insert(idx + 1 if after else idx, new_item)
        return
    items.append(new_item)


def _build_group(elem: ET.Element, attrs: dict[str, str], key: str) -> PvGroup:
    group = PvGroup(
        key=key,
        label=attrs.get("label", ""),
        builtin=False,
        attrs=attrs,
        label_dynamic=attrs.get("getLabel", ""),
    )
    controls: list[PvControl] = []
    for child in elem:
        ctrl = _parse_control(child)
        if ctrl is None:
            continue
        if ctrl.tag == "dialogBoxLauncher":
            # The launcher's id / onAction live on its single inner <button>.
            group.launcher = ctrl.children[0] if ctrl.children else ctrl
        else:
            controls.append(ctrl)
    group.columns = layout_group_controls(controls)
    return group


def _apply_tab(tab: PvTab, tab_el: ET.Element, host: str, notes: list[str]) -> None:
    for grp_el in tab_el:
        if _local(grp_el.tag) != "group":
            continue
        attrs = {k: v for k, v in grp_el.attrib.items() if not k.startswith("{")}
        key, builtin = _identity(attrs)
        if builtin:
            existing = next((g for g in tab.groups if g.key == key), None)
            if _is_false(attrs.get("visible")):
                if existing is not None:
                    tab.groups.remove(existing)
                continue
            if existing is None:
                # Built-in group cloned into this tab (e.g. <group idMso="GroupFont"/>)
                placeholder = PvGroup(key=key, label=_builtin_group_label(key, host), builtin=True)
                _place(tab.groups, placeholder, attrs, notes, f"group '{key}'")
            continue
        if _is_false(attrs.get("visible")):
            continue
        _place(tab.groups, _build_group(grp_el, attrs, key), attrs, notes, f"group '{key}'")


def build_ribbon_preview(xml_text: str, host: str = "excel") -> PvRibbon:
    """Parse customUI XML and return the Ribbon as Office would lay it out."""
    result = PvRibbon()
    text = (xml_text or "").strip()
    if not text:
        return result
    try:
        root = ET.fromstring(text)
    except ET.ParseError as exc:
        result.errors.append(f"XML syntax error: {exc}")
        return result
    if _local(root.tag) != "customUI":
        result.errors.append(f"Root element is <{_local(root.tag)}>, expected <customUI>.")
        return result

    ribbon_el = next((c for c in root if _local(c.tag) == "ribbon"), None)
    for child in root:
        name = _local(child.tag)
        if name == "commands":
            for cmd in child:
                if _local(cmd.tag) == "command":
                    action = cmd.get("onAction") or (
                        "disabled" if _is_false(cmd.get("enabled")) else ""
                    )
                    result.commands.append((cmd.get("idMso", ""), action))
        elif name == "backstage":
            result.has_backstage = True

    result.start_from_scratch = ribbon_el is not None and _is_true(
        ribbon_el.get("startFromScratch")
    )

    tabs: list[PvTab] = []
    for tab_id, tab_label, groups, shown in _builtin_data(host):
        tabs.append(
            PvTab(
                key=tab_id,
                label=tab_label,
                builtin=True,
                groups=[PvGroup(key=g, label=lbl, builtin=True) for g, lbl in groups],
                visible=shown and not result.start_from_scratch,
            )
        )

    if ribbon_el is None:
        result.tabs = [t for t in tabs if t.visible]
        return result

    for section in ribbon_el:
        name = _local(section.tag)
        if name == "qat":
            for holder in section:  # sharedControls / documentControls
                for el in holder:
                    ctrl = _parse_control(el)
                    if ctrl is not None:
                        result.qat.append(ctrl)
        elif name == "tabs":
            for tab_el in section:
                if _local(tab_el.tag) != "tab":
                    continue
                attrs = {k: v for k, v in tab_el.attrib.items() if not k.startswith("{")}
                key, builtin = _identity(attrs)
                if builtin:
                    tab = next((t for t in tabs if t.key == key), None)
                    if tab is None:
                        tab = PvTab(
                            key=key,
                            label=attrs.get("label") or key,
                            builtin=True,
                            groups=[PvGroup(key=f"{key}:builtin", label="Built-in groups", builtin=True)],
                            visible=not result.start_from_scratch,
                        )
                        tabs.append(tab)
                    # Referencing a built-in tab keeps its default visibility (startFromScratch
                    # or a hidden-by-default tab such as Developer); only `visible` changes it.
                    if _is_false(attrs.get("visible")):
                        tab.visible = False
                    elif _is_true(attrs.get("visible")):
                        tab.visible = True
                    _apply_tab(tab, tab_el, host, result.notes)
                    continue
                if _is_false(attrs.get("visible")):
                    continue
                tab = PvTab(
                    key=key,
                    label=attrs.get("label", ""),
                    builtin=False,
                    attrs=attrs,
                    label_dynamic=attrs.get("getLabel", ""),
                )
                _apply_tab(tab, tab_el, host, result.notes)
                _place(tabs, tab, attrs, result.notes, f"tab '{key}'")
        elif name == "contextualTabs":
            for tab_set in section:
                if _local(tab_set.tag) != "tabSet" or _is_false(tab_set.get("visible")):
                    continue
                set_id = tab_set.get("idMso", "")
                for tab_el in tab_set:
                    if _local(tab_el.tag) != "tab":
                        continue
                    attrs = {k: v for k, v in tab_el.attrib.items() if not k.startswith("{")}
                    if _is_false(attrs.get("visible")):
                        continue
                    key, builtin = _identity(attrs)
                    tab = PvTab(
                        key=key,
                        label=attrs.get("label") or key,
                        builtin=builtin,
                        contextual_set=set_id,
                        attrs=attrs,
                        label_dynamic=attrs.get("getLabel", ""),
                    )
                    if builtin:
                        tab.groups.append(
                            PvGroup(key=f"{key}:builtin", label="Built-in groups", builtin=True)
                        )
                    _apply_tab(tab, tab_el, host, result.notes)
                    tabs.append(tab)

    result.tabs = [t for t in tabs if t.visible]
    return result
