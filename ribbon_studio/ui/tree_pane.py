"""
Compact Tree-First Structure Pane (`TreePane`).

Uses a clean native `ttk.Treeview` (`Structure`) so the Ribbon hierarchy stays
uncluttered and readable alongside the Property Inspector.
"""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk
from typing import Callable

from ..config import (
    C_DANGER,
    C_PRIMARY,
    C_SUCCESS,
    C_TEXT,
    C_TEXT_MUTED,
    C_TEXT_SECONDARY,
    C_TREE_EVENT,
    C_TREE_GROUP,
    C_TREE_WARNING,
    FONT_UI,
)
from ..models import RibbonNode

_MORE_CONTROLS = (
    ("ToggleButton", "toggleButton"),
    ("CheckBox", "checkBox"),
    ("DropDown", "dropDown"),
    ("ComboBox", "comboBox"),
    ("EditBox", "editBox"),
    ("Menu", "menu"),
    ("SplitButton", "splitButton"),
    ("Separator", "separator"),
)


class TreePane(ttk.Frame):
    """Left structure explorer with search filter, native Treeview, drag-reorder, and quick bar."""

    def __init__(
        self,
        master: tk.Misc,
        studio,
        *,
        on_select: Callable[[RibbonNode | None], None],
        on_select_event: Callable[[RibbonNode, str], None] | None = None,
    ) -> None:
        super().__init__(master, padding=(6, 6, 4, 6))
        self.studio = studio
        self._on_select = on_select
        self._on_select_event = on_select_event

        self._iid_to_node: dict[str, RibbonNode] = {}
        self._node_to_iid: dict[int, str] = {}
        self._iid_to_path: dict[str, tuple[tuple[str, str], ...]] = {}
        self._iid_to_event: dict[str, tuple[RibbonNode, str]] = {}
        self._event_to_iid: dict[tuple[int, str], str] = {}
        self._pinned_events: dict[int, list[str]] = {}
        self._suppress_select = False
        self._ignore_select_iid: str | None = None
        self._suppress_filter = False
        self._pre_filter_open_state: dict[tuple, bool] | None = None
        self._ctx_menu: tk.Menu | None = None
        self._drag_iid: str | None = None
        self._drag_start_y = 0

        self.filter_var = tk.StringVar(value="")
        self._build_ui()

    # ------------------------------------------------------------------ UI build
    def _build_ui(self) -> None:
        heading = ttk.Frame(self)
        heading.pack(side="top", fill="x", pady=(0, 4))
        ttk.Label(heading, text="Structure", font=FONT_UI, foreground=C_TEXT).pack(side="left")
        self.lbl_counts = ttk.Label(heading, font=FONT_UI, foreground=C_TEXT_MUTED)
        self.lbl_counts.pack(side="right")
        # 1. Compact Search & Expand/Collapse bar
        top = ttk.Frame(self)
        top.pack(side="top", fill="x", pady=(0, 4))

        ttk.Label(top, text="Filter:").pack(side="left", padx=(0, 4))
        self.ent_filter = ttk.Entry(top, textvariable=self.filter_var)
        self.ent_filter.pack(side="left", fill="x", expand=True)
        self.ent_filter.bind("<Escape>", self._on_filter_escape)
        self.filter_var.trace_add("write", self._on_filter_change)

        self.btn_clear_filter = ttk.Button(top, text="×", width=2, command=self._clear_filter)
        self.btn_clear_filter.pack(side="left", padx=(2, 4))
        self.btn_expand_all = ttk.Button(top, text="+", width=2, command=self.expand_all)
        self.btn_expand_all.pack(side="left", padx=(0, 2))
        self.btn_collapse_all = ttk.Button(top, text="−", width=2, command=self.collapse_all)
        self.btn_collapse_all.pack(side="left")
        self._sync_filter_button()

        # 2. Native Treeview (Structure)
        tree_wrap = ttk.Frame(self)
        tree_wrap.pack(side="top", fill="both", expand=True)

        self.tree = ttk.Treeview(
            tree_wrap,
            show="tree",
            selectmode="browse",
        )
        self.tree.heading("#0", text="Structure", anchor="w")
        self.tree.column("#0", width=360, minwidth=180, stretch=True)

        self.tree.tag_configure("root", font=(*FONT_UI, "bold"), foreground=C_TEXT)
        self.tree.tag_configure("tab", font=(*FONT_UI, "bold"), foreground=C_PRIMARY)
        self.tree.tag_configure("group", font=FONT_UI, foreground=C_TREE_GROUP)
        self.tree.tag_configure("control", font=FONT_UI, foreground=C_TEXT_SECONDARY)
        self.tree.tag_configure("separator", font=FONT_UI, foreground=C_TEXT_SECONDARY)
        self.tree.tag_configure("item", font=FONT_UI, foreground=C_TEXT_SECONDARY)
        self.tree.tag_configure("event_ready", font=FONT_UI, foreground=C_SUCCESS)
        self.tree.tag_configure("event_link", font=FONT_UI, foreground=C_TREE_EVENT)
        self.tree.tag_configure("event_warn", font=FONT_UI, foreground=C_TREE_WARNING)
        self.tree.tag_configure("event_danger", font=FONT_UI, foreground=C_DANGER)
        self.tree.tag_configure("event_muted", font=FONT_UI, foreground=C_TEXT_MUTED)

        sb_y = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb_y.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb_y.pack(side="right", fill="y")

        self.tree.bind("<<TreeviewSelect>>", self._handle_select)
        self.tree.bind("<Button-3>", self._show_context_menu)
        self.tree.bind("<Double-Button-1>", self._handle_double_click)
        self.tree.bind("<ButtonPress-1>", self._on_drag_start, add="+")
        self.tree.bind("<B1-Motion>", self._on_drag_motion, add="+")
        self.tree.bind("<ButtonRelease-1>", self._on_drag_end, add="+")

        # 3. Compact Quick-Insert & Reorder bar
        bar = ttk.Frame(self)
        self._bottom_bar = bar
        bar.pack(side="bottom", fill="x", pady=(4, 0))

        ttk.Button(bar, text="+ Tab", width=6, command=self.studio.on_add_tab).pack(side="left", padx=(0, 2))
        ttk.Button(bar, text="+ Group", width=8, command=self.studio.on_add_group).pack(side="left", padx=(0, 2))
        ttk.Button(bar, text="+ Button", width=8, command=self.studio.on_add_button).pack(side="left", padx=(0, 2))

        self.btn_more = ttk.Button(bar, text="+ More ▴", width=8, command=self._open_more_menu)
        self.btn_more.pack(side="left")

        # Pack right-side buttons inside a sub-frame left-to-right so visual & Tab order match (↑ -> ↓ -> Del)
        right_btns = ttk.Frame(bar)
        right_btns.pack(side="right")
        self.btn_move_up = ttk.Button(right_btns, text="↑", width=2, command=self.studio.on_move_up)
        self.btn_move_up.pack(side="left", padx=(0, 2))
        self.btn_move_down = ttk.Button(right_btns, text="↓", width=2, command=self.studio.on_move_down)
        self.btn_move_down.pack(side="left", padx=(0, 2))
        self.btn_delete = ttk.Button(right_btns, text="Del", width=4, command=self.studio.on_delete_node)
        self.btn_delete.pack(side="left")

        self._more_menu = tk.Menu(self, tearoff=False)
        for label, ctype in _MORE_CONTROLS:
            self._more_menu.add_command(
                label=label,
                command=lambda t=ctype: self.studio.on_add_control(t),
            )
        self._more_menu.add_separator()
        self._more_menu.add_command(
            label="Built-in Tab (idMso)...",
            command=self.studio.on_add_builtin_tab,
        )
        self._more_menu.add_command(
            label="Item (for DropDown)",
            command=lambda: self.studio.on_add_control("item"),
        )
        self._more_menu_event_sep_added = False

    def min_required_width(self) -> int:
        """Minimum width so every quick-action button on the bottom bar stays fully visible."""
        # bar reqwidth + TreePane horizontal padding (6 + 4) + 6px breathing gap between left/right groups
        return self._bottom_bar.winfo_reqwidth() + 16

    # ------------------------------------------------------------------ refresh
    @staticmethod
    def _set_btn_enabled(btn: ttk.Button, enabled: bool) -> None:
        if enabled:
            btn.state(["!disabled"])
        else:
            btn.state(["disabled", "!alternate"])

    def _sync_filter_button(self) -> None:
        self._set_btn_enabled(self.btn_clear_filter, bool(self.filter_var.get()))

    def set_action_states(
        self,
        *,
        can_expand: bool,
        can_up: bool,
        can_down: bool,
        can_delete: bool,
    ) -> None:
        self._set_btn_enabled(self.btn_expand_all, can_expand)
        self._set_btn_enabled(self.btn_collapse_all, can_expand)
        self._set_btn_enabled(self.btn_move_up, can_up)
        self._set_btn_enabled(self.btn_move_down, can_down)
        self._set_btn_enabled(self.btn_delete, can_delete)

    def _on_filter_change(self, *_args) -> None:
        self._sync_filter_button()
        if not self._suppress_filter:
            self.refresh()

    def clear_filter_silent(self) -> None:
        """Reset search filter text without triggering a redundant tree rebuild."""
        self._pre_filter_open_state = None
        if self.filter_var.get():
            self._suppress_filter = True
            try:
                self.filter_var.set("")
            finally:
                self._suppress_filter = False
        self._sync_filter_button()

    def _clear_filter(self) -> None:
        self.filter_var.set("")
        self.ent_filter.focus_set()

    def focus_filter(self) -> None:
        """Focus the filter box and select any existing query (Ctrl+F)."""
        self.ent_filter.focus_set()
        if self.filter_var.get():
            self.ent_filter.selection_range(0, "end")
            self.ent_filter.icursor("end")

    def _on_filter_escape(self, _event=None) -> str:
        """Clear filter query (if any) and return keyboard focus to the structure tree."""
        if self.filter_var.get():
            self.filter_var.set("")
        self.tree.focus_set()
        return "break"

    @staticmethod
    def _node_path_key(node: RibbonNode) -> tuple[tuple[str, str], ...]:
        parts: list[tuple[str, str]] = []
        cur: RibbonNode | None = node
        while cur is not None:
            ident = cur.attributes.get("idMso") or cur.attributes.get("idQ") or cur.node_id
            parts.append((cur.node_type, ident))
            cur = cur.parent
        parts.reverse()
        return tuple(parts)

    def _snapshot_open_state(self) -> dict[tuple[tuple[str, str], ...], bool]:
        return {
            path: bool(self.tree.item(iid, "open"))
            for iid, path in self._iid_to_path.items()
            if self.tree.exists(iid)
        }

    def clear_pinned_events(self) -> None:
        self._pinned_events.clear()

    def pin_event(self, node: RibbonNode, attr_name: str) -> None:
        """Keep an unassigned event visible in the tree."""
        pinned = self._pinned_events.setdefault(id(node), [])
        if attr_name not in pinned:
            pinned.append(attr_name)

    def selected_event(self) -> tuple[RibbonNode, str] | None:
        sel = self.tree.selection()
        if not sel:
            return None
        return self._iid_to_event.get(sel[0])

    def insert_event_for_node(self, node: RibbonNode, attr_name: str) -> None:
        """Ensure `attr_name` is visible under `node` in TreePane and open its VBA Event Pane."""
        if not attr_name:
            return
        self.pin_event(node, attr_name)
        self.refresh(select_node=node, select_event=(node, attr_name))
        node_iid = self._node_to_iid.get(id(node))
        if node_iid and self.tree.exists(node_iid):
            self.tree.item(node_iid, open=True)
        ev_iid = self._event_to_iid.get((id(node), attr_name))
        if ev_iid and self.tree.exists(ev_iid):
            self.tree.see(ev_iid)
        if self._on_select_event is not None:
            self._on_select_event(node, attr_name)

    def remove_event_row(self, node: RibbonNode, attr_name: str) -> None:
        """Unpin and clear `attr_name` on `node`, then return selection to `node`."""
        pinned = self._pinned_events.get(id(node))
        if pinned and attr_name in pinned:
            pinned.remove(attr_name)
            if not pinned:
                self._pinned_events.pop(id(node), None)
        if hasattr(self.studio, "apply_callback_binding"):
            self.studio.apply_callback_binding(
                node, attr_name, "", keep_event_selection=False, refresh_inspector=True
            )
        self.refresh(select_node=node)
        self._on_select(node)

    def refresh_event_rows(self) -> None:
        """Update labels and status tags of all displayed virtual Event rows in-place."""
        if not hasattr(self.studio, "format_event_row"):
            return
        for iid, (node, attr_name) in list(self._iid_to_event.items()):
            if not self.tree.exists(iid):
                continue
            macro = self.studio.get_node_event_macro(node, attr_name)
            self.tree.item(
                iid,
                text=self.studio.format_event_row(node, attr_name, macro),
                tags=(self.studio.event_row_tag(node, attr_name, macro),),
            )

    def _matches_filter(self, node: RibbonNode, query: str) -> bool:
        if not query:
            return True
        if query in node.display_text().lower() or query in node.node_id.lower():
            return True
        macro = node.tree_macro()
        if macro and query in macro.lower():
            return True
        if hasattr(self.studio, "list_node_events"):
            for attr_name, ev_macro in self.studio.list_node_events(
                node, self._pinned_events.get(id(node), ())
            ):
                if query in attr_name.lower() or (ev_macro and query in ev_macro.lower()):
                    return True
        attrs = node.attributes
        for key in ("idMso", "imageMso", "image"):
            val = attrs.get(key)
            if val and query in str(val).lower():
                return True
        return False

    def _collect_matching_ids(self, root: RibbonNode, query: str) -> set[int]:
        """Single O(N) bottom-up pass collecting nodes matching `query` or having a matching descendant."""
        matching: set[int] = set()

        def walk(node: RibbonNode) -> bool:
            hit = self._matches_filter(node, query)
            for ch in node.children:
                if walk(ch):
                    hit = True
            if hit:
                matching.add(id(node))
            return hit

        walk(root)
        return matching

    def _update_subtree_paths(self, node: RibbonNode, node_path: tuple[tuple[str, str], ...]) -> None:
        iid = self._node_to_iid.get(id(node))
        if iid:
            self._iid_to_path[iid] = node_path
        for ch in node.children:
            ident = ch.attributes.get("idMso") or ch.attributes.get("idQ") or ch.node_id
            self._update_subtree_paths(ch, node_path + ((ch.node_type, ident),))

    def update_node(self, node: RibbonNode) -> None:
        """Update a single Treeview row in place without rebuilding the tree or losing focus."""
        iid = self._node_to_iid.get(id(node))
        if iid and self.tree.exists(iid):
            self.tree.item(iid, text=node.display_text())
            new_path = self._node_path_key(node)
            if self._iid_to_path.get(iid) != new_path:
                self._update_subtree_paths(node, new_path)
            if hasattr(self.studio, "list_node_events"):
                desired = self.studio.list_node_events(
                    node, self._pinned_events.get(id(node), ())
                )
                current_ev_attrs = [
                    ev_attr
                    for ch_iid in self.tree.get_children(iid)
                    if ch_iid in self._iid_to_event
                    for _n, ev_attr in (self._iid_to_event[ch_iid],)
                ]
                if [a for a, _m in desired] != current_ev_attrs:
                    self.refresh(
                        select_node=self.studio.selected_node,
                        select_event=getattr(self.studio, "selected_event", None),
                    )
                else:
                    for ch_iid in self.tree.get_children(iid):
                        if ch_iid in self._iid_to_event:
                            ev_node, ev_attr = self._iid_to_event[ch_iid]
                            macro = self.studio.get_node_event_macro(ev_node, ev_attr)
                            self.tree.item(
                                ch_iid,
                                text=self.studio.format_event_row(ev_node, ev_attr, macro),
                                tags=(self.studio.event_row_tag(ev_node, ev_attr, macro),),
                            )

    def refresh(
        self,
        select_node: RibbonNode | None = None,
        select_event: tuple[RibbonNode, str] | None = None,
    ) -> None:
        """Rebuild Treeview rows from `studio.ribbon_model` while preserving open state & selection."""
        target = select_node if select_node is not None else self.studio.selected_node
        target_ev = select_event
        if target_ev is None and select_node is None:
            target_ev = getattr(self.studio, "selected_event", None)
        query = self.filter_var.get().strip().lower()

        if query:
            if self._pre_filter_open_state is None:
                self._pre_filter_open_state = self._snapshot_open_state()
            open_state: dict[tuple[tuple[str, str], ...], bool] = {}
            matching_ids: set[int] | None = self._collect_matching_ids(self.studio.ribbon_model, query)
        else:
            if self._pre_filter_open_state is not None:
                open_state = self._pre_filter_open_state
                self._pre_filter_open_state = None
            else:
                open_state = self._snapshot_open_state()
            matching_ids = None

        fallback_to_root = False
        root = self.studio.ribbon_model

        self._suppress_select = True
        try:
            self.tree.delete(*self.tree.get_children(""))
            self._iid_to_node.clear()
            self._node_to_iid.clear()
            self._iid_to_path.clear()
            self._iid_to_event.clear()
            self._event_to_iid.clear()

            self._insert_node("", root, query, matching_ids, open_state, default_open=True, parent_path=())

            ev_iid = (
                self._event_to_iid.get((id(target_ev[0]), target_ev[1]))
                if target_ev is not None
                else None
            )
            if ev_iid and self.tree.exists(ev_iid):
                self._ignore_select_iid = ev_iid
                self.tree.selection_set(ev_iid)
                self.tree.focus(ev_iid)
                self.tree.see(ev_iid)
            elif target is not None and id(target) in self._node_to_iid:
                iid = self._node_to_iid[id(target)]
                self._ignore_select_iid = iid
                self.tree.selection_set(iid)
                self.tree.focus(iid)
                self.tree.see(iid)
            elif id(root) in self._node_to_iid:
                root_iid = self._node_to_iid[id(root)]
                self._ignore_select_iid = root_iid
                self.tree.selection_set(root_iid)
                self.tree.focus(root_iid)
                if target is not root:
                    fallback_to_root = True
        finally:
            self._suppress_select = False

        if fallback_to_root and self.studio.selected_node is not root:
            self._on_select(root)

    @staticmethod
    def _row_tags(node: RibbonNode) -> tuple[str, ...]:
        if node.node_type in ("root", "tab", "group", "item"):
            return (node.node_type,)
        if node.node_type in ("separator", "menuSeparator"):
            return ("separator",)
        return ("control",)

    def _insert_node(
        self,
        parent_iid: str,
        node: RibbonNode,
        query: str,
        matching_ids: set[int] | None,
        open_state: dict[tuple[tuple[str, str], ...], bool],
        default_open: bool,
        parent_path: tuple[tuple[str, str], ...] = (),
    ) -> None:
        if node.node_type != "root" and matching_ids is not None and id(node) not in matching_ids:
            return

        ident = node.attributes.get("idMso") or node.attributes.get("idQ") or node.node_id
        node_path = parent_path + ((node.node_type, ident),)
        is_open = True if query else open_state.get(node_path, default_open)
        iid = self.tree.insert(
            parent_iid,
            "end",
            text=node.display_text(),
            open=is_open,
            tags=self._row_tags(node),
        )
        self._iid_to_node[iid] = node
        self._node_to_iid[id(node)] = iid
        self._iid_to_path[iid] = node_path

        for child in node.children:
            self._insert_node(
                iid, child, query, matching_ids, open_state, default_open=True, parent_path=node_path
            )

        if hasattr(self.studio, "list_node_events"):
            ev_list = self.studio.list_node_events(node, self._pinned_events.get(id(node), ()))
            for attr_name, macro_name in ev_list:
                ev_iid = self.tree.insert(
                    iid,
                    "end",
                    text=self.studio.format_event_row(node, attr_name, macro_name),
                    tags=(self.studio.event_row_tag(node, attr_name, macro_name),),
                )
                self._iid_to_event[ev_iid] = (node, attr_name)
                self._event_to_iid[(id(node), attr_name)] = ev_iid

    def expand_all(self) -> None:
        for iid in self._iid_to_node:
            if self.tree.exists(iid):
                self.tree.item(iid, open=True)

    def collapse_all(self) -> None:
        root_iid = self._node_to_iid.get(id(self.studio.ribbon_model))
        for iid in self._iid_to_node:
            if self.tree.exists(iid) and iid != root_iid:
                self.tree.item(iid, open=False)

    # ------------------------------------------------------------------ events
    def _handle_select(self, _event=None) -> None:
        if self._suppress_select:
            return
        sel = self.tree.selection()
        iid = sel[0] if sel else None
        if self._ignore_select_iid is not None:
            if iid == self._ignore_select_iid:
                return
            self._ignore_select_iid = None
        if iid and iid in self._iid_to_event:
            ev_node, attr_name = self._iid_to_event[iid]
            if self._on_select_event is not None:
                self._on_select_event(ev_node, attr_name)
            else:
                self._on_select(ev_node)
            return
        node = self._iid_to_node.get(iid) if iid else None
        self._on_select(node)

    def _populate_insert_event_menu(self, ev_menu: tk.Menu, node: RibbonNode | None) -> bool:
        if node is None or not hasattr(self.studio, "allowed_node_events"):
            return False
        events = self.studio.allowed_node_events(node)
        if not events:
            return False
        pinned = set(self._pinned_events.get(id(node), ()))
        ev_menu._event_check_vars = []
        for attr in events:
            macro = self.studio.get_node_event_macro(node, attr)
            assigned = bool(macro)
            label = f"{attr}  ({macro})" if assigned else (
                f"{attr}  (unassigned)" if attr in pinned else attr
            )
            checked = tk.BooleanVar(master=ev_menu, value=assigned)
            ev_menu._event_check_vars.append(checked)

            def open_event(n=node, a=attr, state=checked, is_assigned=assigned) -> None:
                # A checkmark reports assignment; clicking still opens the editor.
                state.set(is_assigned)
                self.insert_event_for_node(n, a)

            ev_menu.add_checkbutton(
                label=label,
                variable=checked,
                command=open_event,
            )
        return True

    def _handle_double_click(self, event) -> str | None:
        iid = self.tree.identify_row(event.y)
        node = self._iid_to_node.get(iid)
        if node and node.node_type not in ("root", "separator", "menuSeparator", "dialogBoxLauncher"):
            # Leaf nodes trigger quick rename on double-click; containers keep native toggle
            if not node.children:
                self.studio.on_rename_node()
                return "break"
        return None

    def _more_menu_popup_pos(self) -> tuple[int, int]:
        """Compute `(x, y)` so `_more_menu` opens cleanly above `btn_more` without overlapping it."""
        self._more_menu.update_idletasks()
        # Win32 native popup menus add ~4px vertical border outside Tk's reqheight; add 2px visual gap.
        menu_h = self._more_menu.winfo_reqheight() + 6
        x = self.btn_more.winfo_rootx()
        btn_y = self.btn_more.winfo_rooty()
        min_y = self.studio._virtual_screen_bounds()[1]
        y = btn_y - menu_h
        if y < min_y:
            y = btn_y + self.btn_more.winfo_height()
        return x, y

    def _open_more_menu(self) -> None:
        item_state = "normal" if self.studio._can_add_item(self.studio.selected_node) else "disabled"
        self._more_menu.entryconfigure("Item (for DropDown)", state=item_state)

        # Remove previous dynamic Insert Event entry if present before rebuilding
        last_idx = self._more_menu.index("end")
        if last_idx is not None and self._more_menu_event_sep_added:
            # Remove trailing separator + Insert Event cascade
            self._more_menu.delete(last_idx - 1, last_idx)
            self._more_menu_event_sep_added = False

        sel_node = self.studio.selected_node
        if sel_node is not None and hasattr(self.studio, "allowed_node_events"):
            ev_menu = tk.Menu(self._more_menu, tearoff=False)
            if self._populate_insert_event_menu(ev_menu, sel_node):
                self._more_menu.add_separator()
                self._more_menu.add_cascade(label="Insert Event", menu=ev_menu)
                self._more_menu_event_sep_added = True

        x, y = self._more_menu_popup_pos()
        self._more_menu.tk_popup(x, y)

    # ------------------------------------------------------------------ drag & drop reorder
    def _on_drag_start(self, event) -> None:
        if (
            self.tree.identify_region(event.x, event.y) != "tree"
            or "indicator" in self.tree.identify_element(event.x, event.y)
        ):
            self._drag_iid = None
            return
        iid = self.tree.identify_row(event.y)
        node = self._iid_to_node.get(iid)
        if node is not None and node.node_type != "root" and node.parent is not None:
            self._drag_iid = iid
            self._drag_start_y = event.y
        else:
            self._drag_iid = None

    def _on_drag_motion(self, event) -> None:
        if self._drag_iid and abs(event.y - self._drag_start_y) > 6:
            if self.tree.cget("cursor") != "fleur":
                self.tree.configure(cursor="fleur")

    def _on_drag_end(self, event) -> None:
        src_iid = self._drag_iid
        self._drag_iid = None
        if self.tree.cget("cursor"):
            self.tree.configure(cursor="")
        if not src_iid or abs(event.y - self._drag_start_y) <= 6:
            return
        dst_iid = self.tree.identify_row(event.y)
        if not dst_iid or dst_iid == src_iid:
            return
        src_node = self._iid_to_node.get(src_iid)
        dst_node = self._iid_to_node.get(dst_iid)
        if src_node and dst_node and src_node.parent is not None and src_node.parent is dst_node.parent:
            new_idx = src_node.parent.children.index(dst_node)
            self.studio.reorder_sibling_node(src_node, new_idx)

    # ------------------------------------------------------------------ context menu
    def _show_context_menu(self, event) -> None:
        iid = self.tree.identify_row(event.y)
        ev_target = self._iid_to_event.get(iid) if iid else None
        if ev_target is not None:
            ev_node, attr_name = ev_target
            if iid and self.tree.exists(iid):
                self._suppress_select = True
                try:
                    self._ignore_select_iid = iid
                    self.tree.selection_set(iid)
                    self.tree.focus(iid)
                finally:
                    self._suppress_select = False
                if self._on_select_event is not None:
                    self._on_select_event(ev_node, attr_name)

            if self._ctx_menu is not None:
                try:
                    self._ctx_menu.destroy()
                except tk.TclError:
                    pass
            menu = tk.Menu(self, tearoff=False)
            self._ctx_menu = menu
            menu.add_command(
                label="Control Properties",
                command=lambda n=ev_node: self.studio.select_control_node(n),
            )
            if hasattr(self.studio, "get_node_event_macro") and self.studio.get_node_event_macro(ev_node, attr_name):
                menu.add_command(
                    label="Copy VBA Stub",
                    command=lambda n=ev_node, a=attr_name: self.studio.copy_event_vba_stub(n, a),
                )
            menu.add_separator()
            menu.add_command(
                label="Remove Event (Del)",
                command=lambda n=ev_node, a=attr_name: self.remove_event_row(n, a),
                **self.studio.menu_icon_kwargs("delete"),
            )
            menu.tk_popup(event.x_root, event.y_root)
            return

        node = self._iid_to_node.get(iid) if iid else None
        if iid and self.tree.exists(iid) and node is not None:
            if node is not self.studio.selected_node or getattr(self.studio, "selected_event", None) is not None:
                self._suppress_select = True
                try:
                    self._ignore_select_iid = iid
                    self.tree.selection_set(iid)
                    self.tree.focus(iid)
                finally:
                    self._suppress_select = False
                self._on_select(node)
        else:
            node = self.studio.selected_node
        if node is None:
            return

        if self._ctx_menu is not None:
            try:
                self._ctx_menu.destroy()
            except tk.TclError:
                pass
        menu = tk.Menu(self, tearoff=False)
        self._ctx_menu = menu
        ntype = node.node_type

        if ntype == "root":
            menu.add_command(label="+ Add Tab", command=self.studio.on_add_tab)
            menu.add_command(label="+ Add Built-in Tab...", command=self.studio.on_add_builtin_tab)
            menu.add_separator()
            ev_menu = tk.Menu(menu, tearoff=False)
            if self._populate_insert_event_menu(ev_menu, node):
                menu.add_cascade(label="Insert Event", menu=ev_menu)
                menu.add_separator()
            tpl_menu = tk.Menu(menu, tearoff=False)
            tpl_menu.add_command(
                label="Basic & Medium",
                command=lambda: self.studio.on_apply_template("basic_medium"),
            )
            tpl_menu.add_command(
                label="Advanced (All Controls)",
                command=lambda: self.studio.on_apply_template("advanced_all"),
            )
            menu.add_cascade(label="Load Starter Template", menu=tpl_menu)
        else:
            if ntype == "tab":
                menu.add_command(label="+ Add Group", command=self.studio.on_add_group)
                menu.add_separator()
            elif ntype in ("group", "menu", "splitButton", "box", "buttonGroup"):
                menu.add_command(label="+ Add Button", command=self.studio.on_add_button)
                sub = tk.Menu(menu, tearoff=False)
                for label, ctype in _MORE_CONTROLS:
                    sub.add_command(
                        label=label,
                        command=lambda t=ctype: self.studio.on_add_control(t),
                    )
                menu.add_cascade(label="+ Add Control", menu=sub)
                menu.add_separator()
            elif ntype in ("dropDown", "comboBox", "gallery"):
                menu.add_command(
                    label="+ Add Item",
                    command=lambda: self.studio.on_add_control("item"),
                )
                menu.add_separator()

            ev_menu = tk.Menu(menu, tearoff=False)
            if self._populate_insert_event_menu(ev_menu, node):
                menu.add_cascade(label="Insert Event", menu=ev_menu)
                menu.add_separator()

            if ntype not in ("separator", "menuSeparator", "dialogBoxLauncher") and "idMso" not in node.attributes:
                menu.add_command(label="Rename (F2)", command=self.studio.on_rename_node,
                                 **self.studio.menu_icon_kwargs("rename"))
            if node.tree_macro():
                menu.add_command(label="Copy VBA Stub", command=self.studio.on_copy_selected_vba_stub)
            menu.add_command(label="Duplicate (Ctrl+D)", command=self.studio.on_duplicate_node)
            menu.add_command(label="Copy (Ctrl+C)", command=self.studio.on_copy_node)
            menu.add_command(
                label="Paste (Ctrl+V)",
                command=self.studio.on_paste_node,
                state="normal" if self.studio.has_clipboard() else "disabled",
            )
            menu.add_separator()
            menu.add_command(label="Move Up (Alt+Up)", command=self.studio.on_move_up)
            menu.add_command(label="Move Down (Alt+Down)", command=self.studio.on_move_down)
            menu.add_separator()
            menu.add_command(label="Delete (Del)", command=self.studio.on_delete_node,
                             **self.studio.menu_icon_kwargs("delete"))

        menu.tk_popup(event.x_root, event.y_root)
