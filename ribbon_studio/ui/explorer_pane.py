"""
Ribbon Structure Explorer (`ExplorerPane`): full-height hierarchical Treeview with
left `TreeGutter` (+/- column), live search filter, sibling drag-and-drop reorder,
hover tooltips, and Quick Insert footer (`+ Tab`, `+ Group`, `+ Button`, `+ More`).
"""

import os
import tkinter as tk
from tkinter import ttk
from typing import Callable

from ..config import (
    C_ACCENT,
    C_BG_CARD,
    C_BG_WINDOW,
    C_BORDER,
    C_BORDER_FOCUS,
    C_BORDER_HOVER,
    C_CHIP_BG,
    C_CHIP_HOVER,
    C_SEL_BG,
    C_SEL_FG,
    C_SURFACE_MUTED,
    C_SURFACE_SUBTLE,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_TEXT_SECONDARY,
    C_TREE_BG,
    C_TREE_HOVER_BG,
    FONT_UI_BODY,
    FONT_UI_BODY_BOLD,
    FONT_UI_CAPTION,
    FONT_UI_CAPTION_BOLD,
)
from ..models import RibbonNode
from .context_menu import show_document_context_menu, show_tree_context_menu
from .widgets import (
    FlatPopupMenu,
    SmartHoverTooltip,
    bind_flat_entry_box,
    create_studio_button,
)

_GUTTER_WIDTH = 24
_TREE_ROW_HEIGHT = 30
_EMPTY_HINTS = {
    "tab": "Empty tab — click + Group below",
    "group": "Empty group — click + Button below",
}


class TreeGutter(tk.Canvas):
    """Left gutter rendering straight +/- expand/collapse boxes aligned to Treeview rows."""

    def __init__(self, master: tk.Widget, *, explorer: "ExplorerPane", tree: ttk.Treeview):
        super().__init__(
            master,
            width=_GUTTER_WIDTH,
            bg=C_TREE_BG,
            bd=0,
            highlightthickness=0,
            takefocus=0,
            cursor="arrow",
        )
        self._explorer = explorer
        self._tree = tree
        self._redraw_job: str | None = None
        self._toggles: list[tuple[int, int, int, int, str]] = []
        self._hovered_item: str = ""

        self.bind("<Configure>", lambda _e: self.schedule_redraw())
        self.bind("<Motion>", self._on_motion)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)
        self.bind("<Double-Button-1>", lambda _e: "break")
        self.bind("<MouseWheel>", self._on_mousewheel)
        self.bind("<Destroy>", self._on_destroy)

    def _on_destroy(self, _event=None) -> None:
        if self._redraw_job is not None:
            try:
                self.after_cancel(self._redraw_job)
            except tk.TclError:
                pass
            self._redraw_job = None

    def schedule_redraw(self) -> None:
        if self._redraw_job is not None:
            return
        try:
            self._redraw_job = self.after_idle(self.redraw)
        except tk.TclError:
            self._redraw_job = None

    def _hit(self, x: int, y: int) -> str:
        for x1, y1, x2, y2, iid in self._toggles:
            if x1 <= x <= x2 and y1 <= y <= y2:
                return iid
        return ""

    def redraw(self) -> None:
        self._redraw_job = None
        try:
            if not self.winfo_exists() or not self._tree.winfo_exists():
                return
        except tk.TclError:
            return
        self.delete("all")
        self._toggles.clear()

        height = self.winfo_height()
        if height <= 1:
            return

        sel_set = set(self._tree.selection())
        hover_row = self._explorer._hovered_row

        def walk(parent: str) -> None:
            for iid in self._tree.get_children(parent):
                bbox = self._tree.bbox(iid)
                if bbox:
                    _bx, by, _bw, bh = bbox
                    if by + bh >= 0 and by <= height:
                        if iid in sel_set:
                            self.create_rectangle(0, by, _GUTTER_WIDTH, by + bh, fill=C_SEL_BG, outline="")
                        elif iid == hover_row:
                            self.create_rectangle(0, by, _GUTTER_WIDTH, by + bh, fill=C_TREE_HOVER_BG, outline="")
                        if self._tree.get_children(iid):
                            is_open = bool(self._tree.item(iid, "open"))
                            cx = _GUTTER_WIDTH // 2
                            cy = by + bh // 2
                            r = 6
                            x1, y1, x2, y2 = cx - r, cy - r, cx + r, cy + r
                            hot = iid == self._hovered_item
                            self.create_rectangle(
                                x1,
                                y1,
                                x2,
                                y2,
                                fill=C_CHIP_HOVER if hot else C_BG_CARD,
                                outline=C_ACCENT if hot else C_BORDER_HOVER,
                                width=1,
                            )
                            self.create_line(cx - 3, cy, cx + 3, cy, fill=C_TEXT_PRIMARY, width=1)
                            if not is_open:
                                self.create_line(cx, cy - 3, cx, cy + 3, fill=C_TEXT_PRIMARY, width=1)
                            self._toggles.append((x1 - 3, y1 - 3, x2 + 3, y2 + 3, iid))
                if self._tree.item(iid, "open"):
                    walk(iid)

        walk("")

    def _on_motion(self, event) -> None:
        hit = self._hit(event.x, event.y)
        if hit != self._hovered_item:
            self._hovered_item = hit
            self.configure(cursor="hand2" if hit else "arrow")
            self.redraw()

    def _on_leave(self, _event=None) -> None:
        if self._hovered_item:
            self._hovered_item = ""
            self.configure(cursor="arrow")
            self.redraw()

    def _on_click(self, event) -> str:
        hit = self._hit(event.x, event.y)
        if hit and self._tree.exists(hit):
            self._tree.item(hit, open=not bool(self._tree.item(hit, "open")))
            self.schedule_redraw()
            return "break"
        return ""

    def _on_mousewheel(self, event) -> str:
        delta = int(-1 * (event.delta / 120)) if event.delta else 0
        if delta:
            self._tree.yview_scroll(delta, "units")
            self.schedule_redraw()
        return "break"


class ExplorerPane(tk.Frame):
    """Full-height Ribbon Structure Explorer with search filter, drag-drop, and Quick Insert footer."""

    def __init__(
        self,
        master,
        studio,
        *,
        on_select_node: Callable[[RibbonNode | None, str | None], None] | None = None,
    ):
        super().__init__(master, bg=C_BG_WINDOW, highlightthickness=0)
        self.studio = studio
        self._on_select_node = on_select_node
        self._filter_text: str = ""
        self._filter_var = tk.StringVar(value="")
        self._showing_placeholder: bool = False
        self._placeholder_text: str = "Search controls..."
        self._node_map: dict[str, RibbonNode] = {}
        self._item_map: dict[RibbonNode, str] = {}
        self._file_row_id: str = ""
        self._doc_row_id: str = ""
        self._hovered_row: str = ""
        self._drag_source: str | None = None
        self._suppress_select: bool = False
        self._programmatic_sel_iid: str | None = None
        self._more_menu: FlatPopupMenu | None = None

        self._build()
        self.bind("<Destroy>", self._on_destroy)

    # ------------------------------------------------------------------ lifecycle
    def _on_destroy(self, event=None) -> None:
        if event is not None and event.widget is not self:
            return
        if hasattr(self, "hover_tooltip"):
            self.hover_tooltip.hide()
        if self._more_menu is not None:
            try:
                self._more_menu.close()
            except tk.TclError:
                pass
            self._more_menu = None

    # ------------------------------------------------------------------ build
    def _build(self) -> None:
        # Header: title + expand/collapse chips
        header = tk.Frame(self, bg=C_BG_WINDOW)
        header.pack(side="top", fill="x", pady=(0, 4))
        tk.Label(
            header,
            text="Structure",
            font=FONT_UI_BODY_BOLD,
            bg=C_BG_WINDOW,
            fg=C_TEXT_PRIMARY,
            anchor="w",
        ).pack(side="left", padx=(2, 6))

        disabled_icons = getattr(self.studio, "ui_disabled_icons", {})
        btn_collapse = create_studio_button(
            header,
            "",
            self.collapse_all,
            variant="chip",
            icon=self.studio.ui_icons.get("collapse_all"),
            disabled_icon=disabled_icons.get("collapse_all"),
            tooltip="Collapse All",
        )
        btn_collapse.pack(side="right")
        btn_expand = create_studio_button(
            header,
            "",
            self.expand_all,
            variant="chip",
            icon=self.studio.ui_icons.get("expand_all"),
            disabled_icon=disabled_icons.get("expand_all"),
            tooltip="Expand All",
        )
        btn_expand.pack(side="right", padx=(0, 4))

        # Main Card
        self.card = tk.Frame(
            self,
            bg=C_BG_CARD,
            highlightbackground=C_BORDER,
            highlightthickness=1,
        )
        self.card.pack(side="top", fill="both", expand=True)

        # Search filter bar inside card top
        search_bar = tk.Frame(self.card, bg=C_SURFACE_SUBTLE, padx=6, pady=5)
        search_bar.pack(side="top", fill="x")
        tk.Frame(self.card, bg=C_BORDER, height=1).pack(side="top", fill="x")

        search_box = tk.Frame(
            search_bar,
            bg=C_BG_CARD,
            highlightbackground=C_BORDER,
            highlightthickness=1,
            padx=5,
            pady=2,
        )
        search_box.pack(fill="x")
        tk.Label(
            search_box,
            image=self.studio.ui_icons.get("search", ""),
            bg=C_BG_CARD,
        ).pack(side="left", padx=(0, 4))

        self._search_entry = tk.Entry(
            search_box,
            textvariable=self._filter_var,
            font=FONT_UI_BODY,
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            insertbackground=C_TEXT_PRIMARY,
            relief="flat",
            bd=0,
            highlightthickness=0,
        )
        self._search_entry.pack(side="left", fill="x", expand=True)
        bind_flat_entry_box(search_box, self._search_entry)

        self._btn_clear_filter = tk.Label(
            search_box,
            text="×",
            font=FONT_UI_BODY_BOLD,
            bg=C_BG_CARD,
            fg=C_TEXT_MUTED,
            padx=4,
            cursor="hand2",
        )
        self._btn_clear_filter.bind("<Button-1>", lambda _e: self.clear_filter())
        self._search_entry.bind("<FocusIn>", self._on_search_focus_in, add="+")
        self._search_entry.bind("<FocusOut>", self._on_search_focus_out, add="+")
        self._search_entry.bind("<KeyRelease>", self._on_filter_typed)
        self._search_entry.bind("<Escape>", lambda _e: self.clear_filter())
        self._show_search_placeholder()

        # Quick Insert Footer (packed bottom before tree so it stays pinned)
        tk.Frame(self.card, bg=C_BORDER, height=1).pack(side="bottom", fill="x")
        footer = tk.Frame(self.card, bg=C_SURFACE_SUBTLE, padx=6, pady=5)
        footer.pack(side="bottom", fill="x")

        self._btn_add_tab = create_studio_button(
            footer,
            "+ Tab",
            lambda: self.studio.on_add_tab(),
            variant="chip",
            tooltip="Add a new Custom Tab",
        )
        self._btn_add_tab.pack(side="left", padx=(0, 4))

        self._btn_add_group = create_studio_button(
            footer,
            "+ Group",
            lambda: self.studio.on_add_group(),
            variant="chip",
            tooltip="Add a Group inside the active Tab",
        )
        self._btn_add_group.pack(side="left", padx=(0, 4))

        self._btn_add_btn = create_studio_button(
            footer,
            "+ Button",
            lambda: self.studio.on_add_button(),
            variant="chip",
            tooltip="Add a Button inside the active Group",
        )
        self._btn_add_btn.pack(side="left", padx=(0, 4))

        self._btn_add_more = create_studio_button(
            footer,
            "+ More ▾",
            self._open_more_controls_menu,
            variant="chip",
            tooltip="Insert DropDown, EditBox, Menu, CheckBox, ToggleButton, Separator, or Built-in Group",
        )
        self._btn_add_more.pack(side="left")

        # Tree container
        tree_wrap = tk.Frame(self.card, bg=C_TREE_BG)
        tree_wrap.pack(side="top", fill="both", expand=True)

        self.tree = ttk.Treeview(tree_wrap, show="tree", selectmode="browse")
        self.tree.column("#0", stretch=True, minwidth=160)
        self.tree_gutter = TreeGutter(tree_wrap, explorer=self, tree=self.tree)
        self.tree_scroll = ttk.Scrollbar(
            tree_wrap, orient="vertical", command=self.tree.yview, style="Vertical.TScrollbar"
        )
        self.tree.configure(yscrollcommand=self._on_yscroll)

        self.tree_gutter.pack(side="left", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree_scroll.pack(side="right", fill="y")

        self.tree.tag_configure("row_hover", background=C_TREE_HOVER_BG)
        self.tree.tag_configure("hint", foreground=C_TEXT_MUTED)
        self.tree.tag_configure("preserved", foreground=C_TEXT_SECONDARY)
        self.tree.tag_configure("file", font=FONT_UI_BODY_BOLD, foreground=C_TEXT_PRIMARY)
        self.tree.tag_configure("tab", font=FONT_UI_BODY_BOLD, foreground=C_TEXT_PRIMARY)
        self.tree.tag_configure("group", foreground=C_TEXT_SECONDARY)
        self.hover_tooltip = SmartHoverTooltip(self.tree)

        self.tree.bind("<Configure>", lambda _e: self.tree_gutter.schedule_redraw(), add="+")
        self.tree.bind("<<TreeviewOpen>>", lambda _e: self.tree_gutter.schedule_redraw(), add="+")
        self.tree.bind("<<TreeviewClose>>", lambda _e: self.tree_gutter.schedule_redraw(), add="+")
        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.tree.bind("<Motion>", self._on_motion)
        self.tree.bind("<Leave>", self._on_leave)
        self.tree.bind("<Button-1>", self._on_press)
        self.tree.bind("<B1-Motion>", self._on_drag)
        self.tree.bind("<ButtonRelease-1>", self._on_release)
        self.tree.bind("<Button-3>", self._on_right_click)
        self.tree.bind("<Double-Button-1>", self._on_double_click)
        self.tree.bind("<F2>", lambda _e: self.studio.on_ctx_rename() if hasattr(self.studio, "on_ctx_rename") else None)
        self.tree.bind("<Delete>", lambda _e: self.studio.on_ctx_delete() if hasattr(self.studio, "on_ctx_delete") else None)
        self.tree.bind("<Alt-Up>", lambda _e: self.studio.on_move_up() if hasattr(self.studio, "on_move_up") else None)
        self.tree.bind("<Alt-Down>", lambda _e: self.studio.on_move_down() if hasattr(self.studio, "on_move_down") else None)

    def _open_more_controls_menu(self) -> None:
        st = self.studio
        if getattr(st, "work_copy", None) is None:
            return
        if self._more_menu is None or not self._more_menu.winfo_exists():
            self._more_menu = FlatPopupMenu(self.winfo_toplevel())
            icons = st.ui_icons
            items = (
                ("Group in Built-in Tab...", "tab_builtin", getattr(st, "on_add_builtin_group", None)),
                None,
                ("DropDown...", "dropdown", getattr(st, "on_add_dropdown", None)),
                ("EditBox...", "editbox", getattr(st, "on_add_editbox", None)),
                ("Menu...", "menu", getattr(st, "on_add_menu", None)),
                ("CheckBox...", "checkbox", lambda: st.on_add_special_control("checkBox")),
                ("ToggleButton...", "togglebutton", lambda: st.on_add_special_control("toggleButton")),
                ("Separator", "separator", getattr(st, "on_add_separator", None)),
            )
            for entry in items:
                if entry is None:
                    self._more_menu.add_separator()
                else:
                    label, ico_key, cmd = entry
                    if callable(cmd):
                        self._more_menu.add_command(
                            label=label,
                            image=icons.get(ico_key),
                            command=cmd,
                        )
        self._more_menu.popup_for_widget(self._btn_add_more, prefer_above=True)

    # ------------------------------------------------------------------ filter API
    def _show_search_placeholder(self) -> None:
        if self._filter_text or self._showing_placeholder:
            return
        self._showing_placeholder = True
        self._filter_var.set(self._placeholder_text)
        self._search_entry.configure(fg=C_TEXT_MUTED)

    def _hide_search_placeholder(self) -> None:
        if not self._showing_placeholder:
            return
        self._showing_placeholder = False
        self._filter_var.set("")
        self._search_entry.configure(fg=C_TEXT_PRIMARY)

    def _on_search_focus_in(self, _event=None) -> None:
        self._hide_search_placeholder()

    def _on_search_focus_out(self, _event=None) -> None:
        if not self._filter_var.get().strip():
            self._show_search_placeholder()

    def set_filter(self, query: str) -> None:
        clean = (query or "").strip()
        if clean == self._placeholder_text and self._showing_placeholder:
            clean = ""
        self._filter_text = clean
        if clean:
            self._showing_placeholder = False
            self._search_entry.configure(fg=C_TEXT_PRIMARY)
            if self._filter_var.get() != clean:
                self._filter_var.set(clean)
            if not self._btn_clear_filter.winfo_manager():
                self._btn_clear_filter.pack(side="right")
        else:
            if self._btn_clear_filter.winfo_manager():
                self._btn_clear_filter.pack_forget()
            if self.focus_get() is self._search_entry:
                self._showing_placeholder = False
                self._filter_var.set("")
                self._search_entry.configure(fg=C_TEXT_PRIMARY)
            else:
                self._showing_placeholder = False
                self._show_search_placeholder()
        self.refresh()

    def clear_filter(self) -> None:
        self.set_filter("")

    def _on_filter_typed(self, _event=None) -> None:
        if self._showing_placeholder:
            return
        self.set_filter(self._filter_var.get())

    def visible_nodes(self) -> list[RibbonNode]:
        return list(self._node_map.values())

    def _node_matches_filter(self, node: RibbonNode, needle: str) -> bool:
        haystack = " ".join(
            [
                node.label or "",
                node.node_id or "",
                node.node_type or "",
                node.attributes.get("idMso", ""),
                node.attributes.get("onAction", ""),
                node.attributes.get("onChange", ""),
            ]
        ).lower()
        return needle in haystack

    def _subtree_matches(self, node: RibbonNode, needle: str) -> bool:
        if not needle:
            return True
        if self._node_matches_filter(node, needle):
            return True
        return any(self._subtree_matches(c, needle) for c in node.children)

    # ------------------------------------------------------------------ populate & sync
    def _icon_for_node(self, node: RibbonNode):
        icons = getattr(self.studio, "tree_icons", None) or getattr(self.studio, "ui_icons", {})
        if node.node_type == "tab" and "idMso" in node.attributes:
            return icons.get("tab_builtin", icons.get("tab", ""))
        key_map = {
            "tab": "tab",
            "group": "group",
            "button": "button",
            "dropDown": "dropdown",
            "editBox": "editbox",
            "checkBox": "checkbox",
            "toggleButton": "togglebutton",
            "menu": "menu",
            "splitButton": "button",
            "separator": "separator",
            "menuSeparator": "separator",
            "item": "item",
        }
        key = key_map.get(node.node_type, "button")
        return icons.get(key, "")

    def refresh(self) -> None:
        """Rebuild the Treeview from `studio.ribbon_model` respecting any active search filter."""
        st = self.studio
        has_doc = getattr(st, "work_copy", None) is not None
        prev_selected = getattr(st, "selected_node", None)

        # Remember collapsed nodes when not filtering
        closed_ids: set[str] = set()
        if not self._filter_text:
            for iid, node in self._node_map.items():
                if self.tree.exists(iid) and not self.tree.item(iid, "open"):
                    closed_ids.add(node.node_id)

        self._suppress_select = True
        try:
            self.tree.delete(*self.tree.get_children())
            self._node_map.clear()
            self._item_map.clear()
            self._file_row_id = ""
            self._doc_row_id = ""
            self._hovered_row = ""

            for btn in (self._btn_add_tab, self._btn_add_group, self._btn_add_btn, self._btn_add_more):
                btn.config(state="normal" if has_doc else "disabled")

            if not has_doc:
                self.tree_gutter.schedule_redraw()
                return

            icons = getattr(st, "tree_icons", None) or getattr(st, "ui_icons", {})
            host = st._office_host() if hasattr(st, "_office_host") else "excel"
            fname = os.path.basename(getattr(st, "output_path", "") or "Document")
            # Single clean document root (Tabs sit directly underneath — no redundant wrapper level)
            self._file_row_id = self.tree.insert(
                "",
                "end",
                text=f" {fname}",
                image=icons.get(f"office_{host}", icons.get("open_file", "")),
                open=True,
                tags=("file", "document"),
            )
            self._doc_row_id = self._file_row_id

            needle = self._filter_text.lower()
            model = st.ribbon_model

            def _clean_row_label(n: RibbonNode) -> str:
                if n.node_type == "tab" and "idMso" in n.attributes:
                    return f"{n.label or n.attributes['idMso']}  [Built-in]"
                if n.node_type in ("separator", "menuSeparator"):
                    return "Separator"
                if n.node_type == "dialogBoxLauncher":
                    return "Dialog Launcher"
                return n.label or n.node_id

            def insert_node(parent_iid: str, node: RibbonNode) -> None:
                if needle and not self._subtree_matches(node, needle):
                    return
                is_open = True if needle else (node.node_id not in closed_ids)
                iid = self.tree.insert(
                    parent_iid,
                    "end",
                    text=f" {_clean_row_label(node)}",
                    image=self._icon_for_node(node),
                    open=is_open,
                    tags=(node.node_type,),
                )
                self._node_map[iid] = node
                self._item_map[node] = iid

                if not node.children and not needle and node.node_type in _EMPTY_HINTS:
                    self.tree.insert(
                        iid,
                        "end",
                        text=f" {_EMPTY_HINTS[node.node_type]}",
                        tags=("hint",),
                    )
                else:
                    for ch in node.children:
                        insert_node(iid, ch)

            for tab in model.children:
                insert_node(self._doc_row_id, tab)

            # Preserved advanced blocks (read-only informational rows)
            preserved = model.active_preserved_tags() if hasattr(model, "active_preserved_tags") else []
            if preserved and not needle:
                for tag_name in preserved:
                    clean = tag_name.strip("<>")
                    self.tree.insert(
                        self._doc_row_id,
                        "end",
                        text=f" Preserved: {tag_name}",
                        image=icons.get("shield", ""),
                        tags=("preserved", f"preserved:{clean}"),
                    )

            # Restore selection without firing a stale async <<TreeviewSelect>> bounce-back
            if prev_selected is not None and prev_selected in self._item_map:
                target_iid = self._item_map[prev_selected]
                self._programmatic_sel_iid = target_iid
                self.tree.selection_set(target_iid)
                self.tree.focus(target_iid)
                self.tree.see(target_iid)
            else:
                self._programmatic_sel_iid = None
        finally:
            self._suppress_select = False

        # Keep studio's legacy node-map references synced for context_menu helpers
        st.tree = self.tree
        st._node_map = self._node_map
        st._item_map = self._item_map
        st._file_row_id = self._file_row_id
        st._doc_row_id = self._doc_row_id
        st.hover_tooltip = self.hover_tooltip
        self.tree_gutter.schedule_redraw()

    def select_node(self, node: RibbonNode) -> None:
        iid = self._item_map.get(node)
        if not iid or not self.tree.exists(iid):
            return
        # Ensure ancestors are expanded
        parent = self.tree.parent(iid)
        while parent:
            self.tree.item(parent, open=True)
            parent = self.tree.parent(parent)
        self._suppress_select = True
        try:
            self._programmatic_sel_iid = iid
            self.tree.selection_set(iid)
            self.tree.focus(iid)
            self.tree.see(iid)
        finally:
            self._suppress_select = False
        self.tree_gutter.schedule_redraw()

    def expand_all(self) -> None:
        def walk(parent: str) -> None:
            for iid in self.tree.get_children(parent):
                if self.tree.get_children(iid):
                    self.tree.item(iid, open=True)
                    walk(iid)

        walk("")
        self.tree_gutter.schedule_redraw()

    def collapse_all(self) -> None:
        def walk(parent: str) -> None:
            for iid in self.tree.get_children(parent):
                if self.tree.get_children(iid):
                    if iid in (self._file_row_id, self._doc_row_id):
                        self.tree.item(iid, open=True)
                        walk(iid)
                    else:
                        walk(iid)
                        self.tree.item(iid, open=False)

        walk("")
        self.tree_gutter.schedule_redraw()

    # ------------------------------------------------------------------ events
    def _on_yscroll(self, first, last) -> None:
        self.tree_scroll.set(first, last)
        self.tree_gutter.schedule_redraw()

    def _on_tree_select(self, _event=None) -> None:
        if self._suppress_select:
            return
        sel = self.tree.selection()
        if sel and self._programmatic_sel_iid is not None and sel[0] == self._programmatic_sel_iid:
            self._programmatic_sel_iid = None
            self.tree_gutter.schedule_redraw()
            return
        self._programmatic_sel_iid = None
        if not sel:
            if self._on_select_node:
                self._on_select_node(None, None)
            self.tree_gutter.schedule_redraw()
            return

        iid = sel[0]
        tags = self.tree.item(iid, "tags")
        node = self._node_map.get(iid)
        special: str | None = None
        if node is None:
            if "file" in tags:
                special = "file"
            elif "document" in tags:
                special = "document"
            elif "preserved" in tags:
                block = next((t.split(":", 1)[1] for t in tags if t.startswith("preserved:")), "preserved")
                special = f"preserved:{block}"
        if self._on_select_node:
            self._on_select_node(node, special)
        self.tree_gutter.schedule_redraw()

    def _on_motion(self, event) -> None:
        row = self.tree.identify_row(event.y)
        if row != self._hovered_row:
            if self._hovered_row and self.tree.exists(self._hovered_row):
                tags = tuple(t for t in self.tree.item(self._hovered_row, "tags") if t != "row_hover")
                self.tree.item(self._hovered_row, tags=tags)
            self._hovered_row = row
            if row and self.tree.exists(row):
                tags = self.tree.item(row, "tags")
                if "row_hover" not in tags:
                    self.tree.item(row, tags=tags + ("row_hover",))
                node = self._node_map.get(row)
                if node is not None:
                    self.hover_tooltip.schedule(node.tooltip_summary(), x=event.x_root, y=event.y_root)
                else:
                    self.hover_tooltip.hide()
            else:
                self.hover_tooltip.hide()
            self.tree_gutter.schedule_redraw()

    def _on_leave(self, _event=None) -> None:
        if self._hovered_row and self.tree.exists(self._hovered_row):
            tags = tuple(t for t in self.tree.item(self._hovered_row, "tags") if t != "row_hover")
            self.tree.item(self._hovered_row, tags=tags)
        self._hovered_row = ""
        self.hover_tooltip.hide()
        self.tree_gutter.schedule_redraw()

    def _on_press(self, event) -> None:
        self.hover_tooltip.hide()
        row = self.tree.identify_row(event.y)
        self._drag_source = row if row in self._node_map else None

    def _on_drag(self, event) -> None:
        if not self._drag_source:
            return
        target = self.tree.identify_row(event.y)
        src_node = self._node_map.get(self._drag_source)
        tgt_node = self._node_map.get(target)
        if src_node and tgt_node and src_node is not tgt_node and src_node.parent is tgt_node.parent:
            self.tree.configure(cursor="fleur")
        else:
            self.tree.configure(cursor="arrow")

    def _on_release(self, event) -> None:
        src = self._drag_source
        self._drag_source = None
        self.tree.configure(cursor="arrow")
        if not src:
            return
        target = self.tree.identify_row(event.y)
        src_node = self._node_map.get(src)
        tgt_node = self._node_map.get(target)
        if (
            src_node
            and tgt_node
            and src_node is not tgt_node
            and src_node.parent is not None
            and src_node.parent is tgt_node.parent
            and hasattr(self.studio, "reorder_sibling_node")
        ):
            self.studio.reorder_sibling_node(src_node, tgt_node)

    def _on_double_click(self, event) -> None:
        row = self.tree.identify_row(event.y)
        node = self._node_map.get(row)
        if node is not None and hasattr(self.studio, "on_ctx_rename"):
            self.studio.on_ctx_rename()

    def _on_right_click(self, event) -> None:
        self.hover_tooltip.hide()
        show_tree_context_menu(self.studio, event)
