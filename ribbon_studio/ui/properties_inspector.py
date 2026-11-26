"""
Dockable two-column Properties Inspector for direct viewing and editing of Ribbon node
attributes, identity, appearance, icons, positioning, and VBA callbacks.
"""

from collections.abc import Callable
import os
import tkinter as tk
from tkinter import ttk

from ..config import (
    C_BG_CARD,
    C_BG_WINDOW,
    C_BORDER,
    C_BORDER_FOCUS,
    C_CHIP_BG,
    C_CHIP_HOVER,
    C_ROW_DIVIDER,
    C_SURFACE_ALT,
    C_SURFACE_MUTED,
    C_SURFACE_SUBTLE,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_TEXT_SECONDARY,
    FONT_UI_BODY,
    FONT_UI_BODY_BOLD,
    FONT_UI_CAPTION,
    FONT_UI_CAPTION_BOLD,
)
from ..constants import OFFICE_2007_NS, OFFICE_2010_NS
from ..core import generate_callback_stub, generate_dynamic_callback_stub
from ..models import MACRO_CONTROL_TYPES, RibbonNode, macro_attr_key, node_title, safe_xml_id
from .dialogs import show_vba_stub_dialog
from .widgets import (
    FlatSelector,
    SmartHoverTooltip,
    bind_flat_entry_box,
    bind_hover,
    set_flat_box_error,
    set_window_redraw,
)

_ROW_DIVIDER = C_ROW_DIVIDER
_NAME_COL_BG = C_SURFACE_ALT
_SECTION_BG = C_SURFACE_SUBTLE
_CHIP_BG = C_CHIP_BG
_CHIP_HOVER_BG = C_CHIP_HOVER
_CHIP_BORDER = C_CHIP_HOVER
_ICON_NODE_TYPES = ("button", "toggleButton", "menu", "splitButton")
_SIZE_NODE_TYPES = ("button", "toggleButton", "menu", "splitButton")
_DISPLAY_OPT_NODE_TYPES = ("button", "menu", "splitButton")
_SIZESTRING_NODE_TYPES = ("dropDown", "editBox", "comboBox")
_NO_CALLBACK_NODE_TYPES = ("separator", "menuSeparator", "item")
_SCHEMA_LABELS = {
    OFFICE_2010_NS: "Office 2010+ (customUI14.xml)",
    OFFICE_2007_NS: "Office 2007 (customUI.xml)",
}
_SCHEMA_BY_LABEL = {v: k for k, v in _SCHEMA_LABELS.items()}
_HOST_DISPLAY_NAMES = {
    "excel": "Microsoft Excel",
    "word": "Microsoft Word",
    "powerpoint": "Microsoft PowerPoint",
}
_HOST_SHORT_NAMES = {
    "excel": "Excel",
    "word": "Word",
    "powerpoint": "PowerPoint",
}
_MACRO_EXTS = {
    ".xlsm", ".xlam", ".xlsb", ".xltm", ".xls",
    ".docm", ".dotm", ".doc",
    ".pptm", ".ppam", ".potm", ".ppsm", ".ppt",
}
_NON_MACRO_EXTS = {".xlsx", ".xltx", ".docx", ".dotx", ".pptx", ".potx", ".ppsx"}


def _format_file_size(num_bytes: int) -> str:
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.1f} KB"
    return f"{num_bytes / (1024 * 1024):.2f} MB"


def _ext_host_hint(ext: str) -> str | None:
    if ext.startswith((".doc", ".dot")):
        return "word"
    if ext.startswith((".ppt", ".pot", ".ppa", ".pps")):
        return "powerpoint"
    if ext.startswith(".xls"):
        return "excel"
    return None


class PropertiesInspector(tk.Frame):
    """Compact two-column property grid synchronized with the Visual Tree selection."""

    def __init__(self, master, studio) -> None:
        super().__init__(master, bg=C_BG_WINDOW, highlightthickness=0, cursor="arrow")
        self.studio = studio
        self._active_node: RibbonNode | None = None
        self._preserved_kind: str | None = None
        self._file_selected: bool = False
        self._doc_selected: bool = False
        self._rendered_key: tuple | None = None
        self._loading = False
        self._pending_commits: list[Callable[[], None]] = []
        self._field_updaters: list[Callable[[bool], None]] = []
        self._pools: dict[str, list[dict]] = {
            "section": [],
            "readonly": [],
            "action": [],
            "entry": [],
            "selector_ro": [],
            "selector_edit": [],
        }
        self._pool_cursors: dict[str, int] = {k: 0 for k in self._pools}

        self._build_ui()
        self.refresh(force=True)

    def _new_grid_frame(self) -> tk.Frame:
        frame = tk.Frame(self.canvas, bg=_ROW_DIVIDER, cursor="arrow")
        frame.columnconfigure(0, minsize=92, weight=0)
        frame.columnconfigure(1, weight=1)
        frame.bind("<Configure>", self._on_inner_configure)
        self._bind_mousewheel(frame)
        return frame

    def _bind_dynamic_tip(self, widget: tk.Misc, holder: dict, key: str = "tip") -> None:
        tip = self._tooltip
        widget.bind(
            "<Enter>",
            lambda e, h=holder, k=key: tip.schedule(h[k], x=e.x_root, y=e.y_root) if h.get(k) else None,
            add="+",
        )
        widget.bind("<Leave>", lambda _e: tip.hide(), add="+")
        widget.bind("<ButtonPress>", lambda _e: tip.hide(), add="+")

    def _build_ui(self) -> None:
        self.header = tk.Frame(self, bg=C_BG_WINDOW, cursor="arrow")
        self.header.pack(side="top", fill="x", pady=(2, 4))

        self.lbl_title = tk.Label(
            self.header,
            text="Properties",
            font=("Segoe UI", 9, "bold"),
            bg=C_BG_WINDOW,
            fg=C_TEXT_PRIMARY,
            anchor="w",
            cursor="arrow",
        )
        self.lbl_title.pack(side="left", padx=(2, 6))

        self.lbl_target = tk.Label(
            self.header,
            text="",
            font=("Segoe UI", 9),
            bg=C_BG_WINDOW,
            fg=C_TEXT_MUTED,
            anchor="e",
            cursor="arrow",
        )
        self.lbl_target.pack(side="right", fill="x", expand=True, padx=(0, 2))

        self.card = tk.Frame(
            self,
            bg=C_BG_CARD,
            highlightbackground=C_BORDER,
            highlightthickness=1,
            cursor="arrow",
        )
        self.card.pack(side="top", fill="both", expand=True)
        self._tooltip = SmartHoverTooltip(self.card)

        self.canvas = tk.Canvas(
            self.card,
            bg=C_BG_CARD,
            bd=0,
            highlightthickness=0,
            cursor="arrow",
        )
        self.scrollbar = ttk.Scrollbar(
            self.card,
            orient="vertical",
            command=self.canvas.yview,
            style="Vertical.TScrollbar",
        )
        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")

        self.grid_frame = self._new_grid_frame()
        self._win_id = self.canvas.create_window((0, 0), window=self.grid_frame, anchor="nw")

        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self._bind_mousewheel(self.card)
        self._bind_mousewheel(self.canvas)

    def _on_inner_configure(self, event=None) -> None:
        if event is not None and event.widget is not self.grid_frame:
            return
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event) -> None:
        self.canvas.itemconfigure(self._win_id, width=max(1, event.width))

    def _on_mousewheel(self, event) -> str | None:
        first, last = self.canvas.yview()
        if first <= 0.0 and last >= 1.0:
            return None
        delta = -1 if event.delta > 0 else 1
        self.canvas.yview_scroll(delta, "units")
        return "break"

    def _bind_mousewheel(self, widget) -> None:
        widget.bind("<MouseWheel>", self._on_mousewheel, add="+")

    def _clear_rows(self) -> None:
        self._pending_commits.clear()
        self._field_updaters.clear()
        self._rendered_key = None
        for pool in self._pools.values():
            for slot in pool:
                slot["hide"]()

    def clear_selection(self) -> None:
        """Reset inspector selection so nothing is shown until a file and row are selected."""
        self._file_selected = False
        self._doc_selected = False
        self._preserved_kind = None
        self.refresh(force=False)

    def set_preserved_block(self, block_name: str | None) -> None:
        """Select a preserved XML block row (no direct visual attributes)."""
        self._preserved_kind = block_name
        self._file_selected = False
        self._doc_selected = False
        self.refresh(force=False)

    def set_file_selected(self, selected: bool) -> None:
        """Select or clear the top-level Office file row view."""
        self._file_selected = bool(selected)
        if selected:
            self._preserved_kind = None
            self._doc_selected = False
        self.refresh(force=False)

    def set_document_selected(self, selected: bool) -> None:
        """Select or clear the `<customUI>` document row view."""
        self._doc_selected = bool(selected)
        if selected:
            self._preserved_kind = None
            self._file_selected = False
        self.refresh(force=False)

    def flush_pending_edits(self) -> None:
        """Commit any unsubmitted inline Entry value before switching rows."""
        for commit_fn in list(self._pending_commits):
            try:
                commit_fn()
            except Exception:
                pass

    def _build_layout_key(self, node: RibbonNode | None) -> tuple:
        if getattr(self.studio, "work_copy", None) is None:
            return ("empty",)
        if node is None:
            if self._file_selected:
                return ("file",)
            if self._doc_selected:
                return ("root",)
            if self._preserved_kind:
                return ("preserved", self._preserved_kind)
            return ("empty",)
        attrs = node.attributes
        locked_id_attr = next((a for a in ("idMso", "idQ") if a in attrs), None)
        is_builtin_tab = node.node_type == "tab" and locked_id_attr == "idMso"
        show_pos = (node.node_type == "tab" and not is_builtin_tab) or (
            node.node_type == "group"
            and node.parent is not None
            and "idMso" in node.parent.attributes
        )
        align_non_end = "insertAfterMso" in attrs or "insertBeforeMso" in attrs
        return (
            "node",
            node.node_type,
            locked_id_attr,
            show_pos,
            align_non_end,
        )

    def _set_redraw(self, enabled: bool) -> None:
        set_window_redraw(self.card, enabled)

    @staticmethod
    def _order_children_top_down(frame: tk.Frame) -> None:
        """Align Win32 child HWND stacking order top-to-bottom by grid row/column."""
        gridded = []
        for child in frame.winfo_children():
            info = child.grid_info()
            if info:
                gridded.append((int(info.get("row", 0)), int(info.get("column", 0)), child))
        gridded.sort(key=lambda item: (item[0], item[1]), reverse=True)
        for _r, _c, child in gridded:
            child.lift()

    def _acquire_slot(self, pool_name: str, factory: Callable[[], dict]) -> dict:
        pool = self._pools[pool_name]
        idx = self._pool_cursors[pool_name]
        self._pool_cursors[pool_name] = idx + 1
        if idx < len(pool):
            return pool[idx]
        slot = factory()
        pool.append(slot)
        return slot

    def refresh(self, force: bool = False) -> None:
        """Synchronize the inspector view with `studio.selected_node` (empty until file + row)."""
        node = getattr(self.studio, "selected_node", None)
        if node is not None:
            self._preserved_kind = None
            self._file_selected = False
            self._doc_selected = False

        key = self._build_layout_key(node)
        prev_node = self._active_node
        self._active_node = node
        self._update_header(node)
        node_changed = (prev_node is not node) or (key != self._rendered_key)

        if not force and key == self._rendered_key:
            if self._field_updaters:
                self._loading = True
                try:
                    for updater in list(self._field_updaters):
                        updater(node_changed)
                finally:
                    self._loading = False
            return

        self._set_redraw(False)
        self._loading = True
        try:
            for k in self._pool_cursors:
                self._pool_cursors[k] = 0
            self._field_updaters = []
            self._pending_commits = []
            self._rendered_key = key

            row_idx = 0
            if key == ("empty",):
                pass
            elif key == ("file",):
                row_idx = self._populate_file_root(row_idx)
            elif key[0] == "preserved" and self._preserved_kind:
                row_idx = self._populate_preserved(row_idx, self._preserved_kind)
            elif key == ("root",):
                row_idx = self._populate_document_root(row_idx)
            else:
                row_idx = self._populate_node(row_idx, node)

            for pool_name, cursor in self._pool_cursors.items():
                for slot in self._pools[pool_name][cursor:]:
                    slot["hide"]()

            self._order_children_top_down(self.grid_frame)

            self.canvas.yview_moveto(0.0)
            cw = self.canvas.winfo_width()
            if cw > 1:
                self.canvas.itemconfigure(self._win_id, width=cw)
            self.grid_frame.update_idletasks()
            self.canvas.configure(scrollregion=self.canvas.bbox("all"))
            self.canvas.yview_moveto(0.0)
        finally:
            self._loading = False
            self._set_redraw(True)

    def _update_header(self, node: RibbonNode | None) -> None:
        if getattr(self.studio, "work_copy", None) is None:
            txt = ""
        elif node is not None:
            ident = node.attributes.get("idMso") or node.attributes.get("idQ") or node.node_id
            txt = f"{node_title(node.node_type)} · {ident}"
        elif self._file_selected:
            fname = os.path.basename(getattr(self.studio, "output_path", "") or "") or "No File"
            txt = f"File · {fname}"
        elif self._doc_selected:
            part = getattr(self.studio, "_xml_part_label", "customUI14.xml")
            txt = f"Document · {part}"
        elif self._preserved_kind:
            txt = f"Preserved · <{self._preserved_kind}>"
        else:
            txt = ""
        if len(txt) > 34:
            txt = txt[:32] + "…"
        if self.lbl_target.cget("text") != txt:
            self.lbl_target.config(text=txt)

    # ------------------------------------------------------------------
    # Pooled row builders (2-column uniform property grid)
    # ------------------------------------------------------------------
    def _make_name_lbl(self) -> tuple[tk.Label, dict]:
        tip_holder = {"tip": ""}
        lbl = tk.Label(
            self.grid_frame,
            text="",
            font=("Segoe UI", 9),
            bg=_NAME_COL_BG,
            fg=C_TEXT_SECONDARY,
            anchor="w",
            padx=10,
            pady=5,
            cursor="arrow",
        )
        self._bind_mousewheel(lbl)
        self._bind_dynamic_tip(lbl, tip_holder)
        return lbl, tip_holder

    def _make_chip_slot(self, parent: tk.Misc) -> dict:
        state: dict[str, object] = {"cmd": None, "tip": ""}
        chip = tk.Label(
            parent,
            text="",
            font=FONT_UI_CAPTION,
            bg=_CHIP_BG,
            fg=C_TEXT_PRIMARY,
            padx=6,
            pady=2,
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=_CHIP_BORDER,
            highlightcolor=C_BORDER_FOCUS,
            takefocus=1,
            cursor="hand2",
        )
        bind_hover(chip, _CHIP_BG, _CHIP_HOVER_BG)

        def _trigger(_e=None, s=state) -> str:
            if callable(s["cmd"]):
                s["cmd"]()
            return "break"

        chip.bind("<Button-1>", _trigger)
        chip.bind("<Return>", _trigger)
        chip.bind("<KP_Enter>", _trigger)
        chip.bind("<space>", _trigger)
        chip.bind("<FocusIn>", lambda _e, w=chip: w.configure(highlightbackground=C_BORDER_FOCUS), add="+")
        chip.bind("<FocusOut>", lambda _e, w=chip: w.configure(highlightbackground=_CHIP_BORDER), add="+")
        self._bind_mousewheel(chip)
        self._bind_dynamic_tip(chip, state)
        state["widget"] = chip
        return state

    def _sync_chips(
        self,
        parent: tk.Misc,
        chip_pool: list[dict],
        actions: list[tuple[str, Callable[[], None], str]] | None,
        *,
        pad_first: int = 4,
    ) -> None:
        items = actions or []
        for idx, (chip_text, chip_cmd, chip_tip) in enumerate(items):
            if idx >= len(chip_pool):
                chip_pool.append(self._make_chip_slot(parent))
            slot = chip_pool[idx]
            slot["cmd"] = chip_cmd
            slot["tip"] = chip_tip
            w: tk.Label = slot["widget"]
            if w.cget("text") != chip_text:
                w.config(text=chip_text)
            w.pack(side="left", padx=(pad_first if idx == 0 else 4, 0))
        for extra in chip_pool[len(items):]:
            extra["cmd"] = None
            extra["tip"] = ""
            extra["widget"].pack_forget()

    def _add_section(self, row_idx: int, title: str) -> int:
        def _create() -> dict:
            lbl = tk.Label(
                self.grid_frame,
                text="",
                font=("Segoe UI", 8, "bold"),
                bg=_SECTION_BG,
                fg=C_TEXT_MUTED,
                anchor="w",
                padx=10,
                pady=4,
                cursor="arrow",
            )
            self._bind_mousewheel(lbl)
            return {
                "lbl": lbl,
                "hide": lambda l=lbl: (l.grid_remove(), l.config(text="")),
            }

        slot = self._acquire_slot("section", _create)
        lbl: tk.Label = slot["lbl"]
        upper = title.upper()
        if lbl.cget("text") != upper:
            lbl.config(text=upper)
        lbl.grid(
            row=row_idx,
            column=0,
            columnspan=2,
            sticky="ew",
            pady=(1 if row_idx > 0 else 0, 1),
        )
        return row_idx + 1

    def _add_readonly_row(
        self,
        row_idx: int,
        name: str,
        value_fn: Callable[[], str],
        tooltip: str = "",
        muted: bool = False,
    ) -> int:
        def _create() -> dict:
            name_lbl, tip_holder = self._make_name_cell_pair()
            val_lbl = tk.Label(
                self.grid_frame,
                text="",
                font=("Segoe UI", 9),
                bg=C_BG_CARD,
                fg=C_TEXT_PRIMARY,
                anchor="w",
                padx=9,
                pady=5,
                cursor="arrow",
            )
            self._bind_mousewheel(val_lbl)
            state: dict[str, object] = {"fn": None}

            def _refresh(_node_changed: bool = False, s=state, vl=val_lbl) -> None:
                fn = s["fn"]
                if fn is None:
                    return
                fresh = fn()
                if vl.cget("text") != fresh:
                    vl.config(text=fresh)

            return {
                "name_lbl": name_lbl,
                "tip_holder": tip_holder,
                "val_lbl": val_lbl,
                "state": state,
                "refresh": _refresh,
                "hide": lambda nl=name_lbl, vl=val_lbl: (
                    nl.grid_remove(),
                    vl.grid_remove(),
                    nl.config(text=""),
                ),
            }

        slot = self._acquire_slot("readonly", _create)
        slot["tip_holder"]["tip"] = tooltip
        slot["state"]["fn"] = value_fn
        slot["name_lbl"].config(text=name)
        slot["val_lbl"].config(
            text=value_fn(),
            fg=C_TEXT_MUTED if muted else C_TEXT_PRIMARY,
        )
        slot["name_lbl"].grid(row=row_idx, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
        slot["val_lbl"].grid(row=row_idx, column=1, sticky="nsew", pady=(0, 1))
        self._field_updaters.append(slot["refresh"])
        return row_idx + 1

    def _make_name_cell_pair(self) -> tuple[tk.Label, dict]:
        return self._make_name_lbl()

    def _add_action_row(
        self,
        row_idx: int,
        name: str,
        *,
        value_fn: Callable[[], str] | None = None,
        actions: list[tuple[str, Callable[[], None], str]] | None = None,
        tooltip: str = "",
    ) -> int:
        def _create() -> dict:
            name_lbl, tip_holder = self._make_name_lbl()
            cell = tk.Frame(self.grid_frame, bg=C_BG_CARD, padx=6, pady=3, cursor="arrow")
            self._bind_mousewheel(cell)
            val_lbl = tk.Label(
                cell,
                text="",
                font=("Segoe UI", 9),
                bg=C_BG_CARD,
                fg=C_TEXT_PRIMARY,
                anchor="w",
                padx=3,
                pady=2,
                cursor="arrow",
            )
            self._bind_mousewheel(val_lbl)
            chip_pool: list[dict] = []
            state: dict[str, object] = {"fn": None}

            def _refresh(_node_changed: bool = False, s=state, vl=val_lbl) -> None:
                fn = s["fn"]
                if fn is None:
                    return
                fresh = fn()
                if vl.cget("text") != fresh:
                    vl.config(text=fresh)

            return {
                "name_lbl": name_lbl,
                "tip_holder": tip_holder,
                "cell": cell,
                "val_lbl": val_lbl,
                "chip_pool": chip_pool,
                "state": state,
                "refresh": _refresh,
                "hide": lambda nl=name_lbl, c=cell: (
                    nl.grid_remove(),
                    c.grid_remove(),
                    nl.config(text=""),
                ),
            }

        slot = self._acquire_slot("action", _create)
        slot["tip_holder"]["tip"] = tooltip
        slot["name_lbl"].config(text=name)
        slot["state"]["fn"] = value_fn
        val_lbl: tk.Label = slot["val_lbl"]
        if value_fn is not None:
            val_lbl.config(text=value_fn())
            val_lbl.pack(side="left", fill="x", expand=True)
            self._field_updaters.append(slot["refresh"])
        else:
            val_lbl.pack_forget()
        self._sync_chips(
            slot["cell"],
            slot["chip_pool"],
            actions,
            pad_first=4 if value_fn is not None else 0,
        )
        slot["name_lbl"].grid(row=row_idx, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
        slot["cell"].grid(row=row_idx, column=1, sticky="nsew", pady=(0, 1))
        return row_idx + 1

    def _add_entry_row(
        self,
        row_idx: int,
        name: str,
        getter: Callable[[], str],
        committer: Callable[[str], bool],
        *,
        tooltip: str = "",
        readonly: bool = False,
        actions: list[tuple[str, Callable[[], None], str]] | None = None,
    ) -> int:
        def _create() -> dict:
            name_lbl, tip_holder = self._make_name_lbl()
            cell = tk.Frame(self.grid_frame, bg=C_BG_CARD, padx=6, pady=3, cursor="arrow")
            self._bind_mousewheel(cell)
            box = tk.Frame(cell, bg=C_BG_CARD, padx=5, pady=2)
            box.pack(side="left", fill="x", expand=True)
            var = tk.StringVar(self.grid_frame)
            ent = tk.Entry(
                box,
                textvariable=var,
                width=10,
                font=("Segoe UI", 9),
                bg=C_BG_CARD,
                fg=C_TEXT_PRIMARY,
                readonlybackground="#f8fafc",
            )
            ent.pack(fill="x", expand=True)
            bind_flat_entry_box(box, ent)
            self._bind_mousewheel(box)
            self._bind_mousewheel(ent)
            chip_pool: list[dict] = []
            state: dict[str, object] = {
                "last": "",
                "committing": False,
                "readonly": False,
                "getter": None,
                "committer": None,
            }

            def _commit(_event=None) -> None:
                if self._loading or state["readonly"] or state["committing"]:
                    return
                current = var.get()
                if current == state["last"]:
                    return
                target_node = self._active_node
                comm = state["committer"]
                get_fn = state["getter"]
                if not callable(comm) or not callable(get_fn):
                    return
                state["committing"] = True
                try:
                    ok = comm(current)
                    if not ent.winfo_exists() or self._active_node is not target_node:
                        return
                    if ok:
                        set_flat_box_error(box, False)
                        state["last"] = get_fn()
                        if var.get() != state["last"]:
                            var.set(state["last"])
                    else:
                        var.set(state["last"])
                        set_flat_box_error(box, True, auto_clear_ms=2000)
                finally:
                    state["committing"] = False

            def _revert(_event=None) -> str:
                var.set(state["last"])
                return "break"

            def _refresh_val(node_changed: bool = False) -> None:
                if node_changed:
                    set_flat_box_error(box, False)
                if not state["readonly"] and not node_changed:
                    try:
                        if self.focus_get() is ent:
                            return
                    except Exception:
                        pass
                get_fn = state["getter"]
                if not callable(get_fn):
                    return
                fresh = get_fn()
                state["last"] = fresh
                if var.get() != fresh:
                    var.set(fresh)

            ent.bind("<Return>", lambda _e: (_commit(), "break")[1])
            ent.bind("<KP_Enter>", lambda _e: (_commit(), "break")[1])
            ent.bind("<FocusOut>", _commit, add="+")
            ent.bind("<Escape>", _revert)

            return {
                "name_lbl": name_lbl,
                "tip_holder": tip_holder,
                "cell": cell,
                "box": box,
                "ent": ent,
                "var": var,
                "chip_pool": chip_pool,
                "state": state,
                "commit": _commit,
                "refresh": _refresh_val,
                "hide": lambda nl=name_lbl, c=cell: (
                    nl.grid_remove(),
                    c.grid_remove(),
                    nl.config(text=""),
                ),
            }

        slot = self._acquire_slot("entry", _create)
        slot["tip_holder"]["tip"] = tooltip
        slot["name_lbl"].config(text=name)
        st = slot["state"]
        st["readonly"] = readonly
        st["getter"] = getter
        st["committer"] = committer
        st["committing"] = False
        fresh = getter()
        st["last"] = fresh
        slot["var"].set(fresh)

        ent: tk.Entry = slot["ent"]
        box: tk.Frame = slot["box"]
        set_flat_box_error(box, False)
        if readonly:
            box.configure(bg=C_SURFACE_MUTED, cursor="arrow")
            ent.configure(state="readonly", bg=C_SURFACE_MUTED, fg=C_TEXT_MUTED, cursor="arrow")
        else:
            box.configure(bg=C_BG_CARD, cursor="xterm")
            ent.configure(state="normal", bg=C_BG_CARD, fg=C_TEXT_PRIMARY, cursor="xterm")
            self._pending_commits.append(slot["commit"])

        self._sync_chips(slot["cell"], slot["chip_pool"], actions)
        slot["name_lbl"].grid(row=row_idx, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
        slot["cell"].grid(row=row_idx, column=1, sticky="nsew", pady=(0, 1))
        self._field_updaters.append(slot["refresh"])
        return row_idx + 1

    def _add_combobox_row(
        self,
        row_idx: int,
        name: str,
        values_fn: Callable[[], list[str]],
        getter: Callable[[], str],
        committer: Callable[[str], bool],
        *,
        tooltip: str = "",
        editable: bool = False,
        actions: list[tuple[str, Callable[[], None], str]] | None = None,
    ) -> int:
        pool_key = "selector_edit" if editable else "selector_ro"

        def _create() -> dict:
            name_lbl, tip_holder = self._make_name_lbl()
            cell = tk.Frame(self.grid_frame, bg=C_BG_CARD, padx=6, pady=3, cursor="arrow")
            self._bind_mousewheel(cell)
            sel = FlatSelector(cell, editable=editable)
            sel.pack(side="left", fill="x", expand=True)
            self._bind_mousewheel(sel)
            if sel.label is not None:
                self._bind_mousewheel(sel.label)
            if sel.entry is not None:
                self._bind_mousewheel(sel.entry)
            self._bind_mousewheel(sel.chevron)
            chip_pool: list[dict] = []
            state: dict[str, object] = {
                "last": "",
                "committing": False,
                "values_fn": None,
                "getter": None,
                "committer": None,
            }

            def _commit(_event=None) -> None:
                if self._loading or state["committing"]:
                    return
                current = sel.get()
                if current == state["last"]:
                    return
                target_node = self._active_node
                comm = state["committer"]
                get_fn = state["getter"]
                if not callable(comm) or not callable(get_fn):
                    return
                state["committing"] = True
                try:
                    ok = comm(current)
                    if not sel.winfo_exists() or self._active_node is not target_node:
                        return
                    if ok:
                        set_flat_box_error(sel, False)
                        state["last"] = get_fn()
                    else:
                        set_flat_box_error(sel, True, auto_clear_ms=2000)
                    sel.set(state["last"])
                finally:
                    state["committing"] = False

            def _refresh_val(node_changed: bool = False) -> None:
                if node_changed:
                    sel.set_error(False)
                vfn = state["values_fn"]
                gfn = state["getter"]
                if not callable(vfn) or not callable(gfn):
                    return
                vals = vfn()
                if list(sel.cget("values")) != vals:
                    sel.configure(values=vals)
                fresh = gfn()
                state["last"] = fresh
                if sel.get() != fresh:
                    sel.set(fresh)

            sel.bind("<<ComboboxSelected>>", _commit, add="+")
            if editable:
                sel.bind("<Return>", lambda _e: (_commit(), "break")[1])
                sel.bind("<FocusOut>", _commit, add="+")
                sel.bind("<Escape>", lambda _e: (sel.set(state["last"]), "break")[1])

            return {
                "name_lbl": name_lbl,
                "tip_holder": tip_holder,
                "cell": cell,
                "sel": sel,
                "chip_pool": chip_pool,
                "state": state,
                "commit": _commit,
                "refresh": _refresh_val,
                "hide": lambda nl=name_lbl, c=cell: (
                    nl.grid_remove(),
                    c.grid_remove(),
                    nl.config(text=""),
                ),
            }

        slot = self._acquire_slot(pool_key, _create)
        slot["tip_holder"]["tip"] = tooltip
        slot["name_lbl"].config(text=name)
        st = slot["state"]
        st["values_fn"] = values_fn
        st["getter"] = getter
        st["committer"] = committer
        st["committing"] = False
        sel: FlatSelector = slot["sel"]
        sel.set_error(False)
        sel.configure(values=values_fn())
        fresh = getter()
        st["last"] = fresh
        sel.set(fresh)

        if editable:
            self._pending_commits.append(slot["commit"])
        self._sync_chips(slot["cell"], slot["chip_pool"], actions)
        slot["name_lbl"].grid(row=row_idx, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
        slot["cell"].grid(row=row_idx, column=1, sticky="nsew", pady=(0, 1))
        self._field_updaters.append(slot["refresh"])
        return row_idx + 1

    # ------------------------------------------------------------------
    # Node-specific inspector layouts
    # ------------------------------------------------------------------
    def _populate_preserved(self, row_idx: int, block_name: str) -> int:
        row_idx = self._add_section(row_idx, "Preserved XML Block")
        row_idx = self._add_readonly_row(row_idx, "Section", lambda b=block_name: f"<{b}>")
        row_idx = self._add_readonly_row(
            row_idx,
            "Editing",
            lambda: "Edit directly in XML Editor",
            muted=True,
        )
        return self._add_action_row(
            row_idx,
            "Action",
            actions=[
                (
                    "Focus XML Editor",
                    lambda: self.studio.txt_xml.focus_set(),
                    "Jump cursor to XML Editor",
                ),
            ],
        )

    def _ribbon_summary_text(self) -> str:
        model = self.studio.ribbon_model
        tabs = len([c for c in model.children if c.node_type == "tab"])
        ctrls = 0
        stack = list(model.children)
        while stack:
            n = stack.pop()
            if n.node_type not in ("tab", "group"):
                ctrls += 1
            stack.extend(n.children)
        return f"{tabs} tab(s), {ctrls} control(s), {len(self.studio.custom_icons)} icon(s)"

    def _populate_file_root(self, row_idx: int) -> int:
        studio = self.studio

        def _file_name() -> str:
            return os.path.basename(studio.output_path) if studio.output_path else ""

        def _file_type() -> str:
            if studio.work_copy is None:
                return ""
            host = studio._office_host()
            base_name = _HOST_DISPLAY_NAMES.get(host, "Microsoft Office")
            ext = os.path.splitext(studio.output_path or studio.work_copy.source_path)[1].lower()
            ext_hint = _ext_host_hint(ext)
            if ext and ext_hint and ext_hint != host:
                return f"{base_name} ({ext} · structure: {_HOST_SHORT_NAMES[host]})"
            return f"{base_name} ({ext or 'OpenXML'})"

        def _vba_support() -> str:
            if studio.work_copy is None:
                return ""
            snap = getattr(studio, "vba_snapshot", None)
            if snap is not None:
                return f"Macro-Enabled ({len(snap.modules)} module(s))"
            macro_flag = getattr(studio, "_detected_macro_enabled", None)
            if macro_flag is None:
                ext = os.path.splitext(studio.output_path or studio.work_copy.source_path)[1].lower()
                if ext in _MACRO_EXTS:
                    macro_flag = True
                elif ext in _NON_MACRO_EXTS:
                    macro_flag = False
            if macro_flag is True:
                return "Macro-Enabled (VBA)"
            if macro_flag is False:
                return "Macro-Free (No VBA)"
            return "Unknown"

        def _file_size() -> str:
            if studio.work_copy is None:
                return ""
            target = studio.work_copy.path if os.path.exists(studio.work_copy.path) else studio.output_path
            try:
                return _format_file_size(os.path.getsize(target))
            except OSError:
                return ""

        def _folder_path() -> str:
            return os.path.dirname(studio.output_path) if studio.output_path else ""

        def _ui_version() -> str:
            return _SCHEMA_LABELS.get(studio._xml_namespace, _SCHEMA_LABELS[OFFICE_2010_NS])

        row_idx = self._add_section(row_idx, "Office File")
        row_idx = self._add_entry_row(
            row_idx,
            "File Name",
            _file_name,
            lambda _v: False,
            readonly=True,
            tooltip="Opened Office document file name",
        )
        row_idx = self._add_entry_row(
            row_idx,
            "Location",
            _folder_path,
            lambda _v: False,
            readonly=True,
            tooltip="Folder containing the document",
        )
        row_idx = self._add_readonly_row(
            row_idx,
            "File Type",
            _file_type,
            tooltip="Office application detected from the OpenXML package structure",
        )
        row_idx = self._add_readonly_row(
            row_idx,
            "UI Version",
            _ui_version,
            tooltip="Office Custom UI XML version (customUI14.xml / customUI.xml)",
        )
        row_idx = self._add_readonly_row(
            row_idx,
            "VBA / Macro",
            _vba_support,
            tooltip="Whether this document format supports embedded VBA macros",
        )
        row_idx = self._add_readonly_row(row_idx, "File Size", _file_size, muted=True)
        return row_idx

    def _populate_document_root(self, row_idx: int) -> int:
        studio = self.studio

        row_idx = self._add_section(row_idx, "Document (<customUI>)")
        row_idx = self._add_combobox_row(
            row_idx,
            "Schema",
            lambda: list(_SCHEMA_LABELS.values()),
            lambda: _SCHEMA_LABELS.get(studio._xml_namespace, _SCHEMA_LABELS[OFFICE_2010_NS]),
            lambda chosen: self._change_schema(_SCHEMA_BY_LABEL.get(chosen, OFFICE_2010_NS)),
            tooltip="Target Office Custom UI XML namespace",
        )
        row_idx = self._add_entry_row(
            row_idx,
            "onLoad",
            lambda: studio.ribbon_model.attributes.get("onLoad", ""),
            lambda val: studio.apply_onload_callback(val, show_stub=False),
            tooltip="VBA Sub run once when the Ribbon loads (e.g. Ribbon_OnLoad)",
            actions=[
                (
                    "Stub",
                    lambda: self._open_onload_stub(),
                    "Preview / copy VBA onLoad Sub stub",
                ),
            ],
        )
        row_idx = self._add_readonly_row(row_idx, "Summary", self._ribbon_summary_text, muted=True)
        return row_idx

    def _change_schema(self, target_ns: str) -> bool:
        if target_ns == self.studio._xml_namespace:
            return True
        if not self.studio._confirm_schema_change(target_ns):
            self.studio.set_message("CustomUI schema change cancelled.", level="idle")
            return False
        self.studio._push_tree_undo("Change XML Schema Version")
        self.studio._set_xml_schema_version(target_ns)
        self.studio.sync_model_to_code()
        self.studio.set_message(f"Switched schema to {self.studio._xml_part_label}", level="success")
        return True

    def _open_onload_stub(self) -> None:
        cur = self.studio.ribbon_model.attributes.get("onLoad", "").strip() or "Ribbon_OnLoad"
        stub = generate_dynamic_callback_stub("onLoad", cur, "customUI")
        show_vba_stub_dialog(self.studio, stub, node_label=f"customUI (onLoad={cur})")

    def _open_dynamic_stub(self, node: RibbonNode, attr_name: str) -> None:
        cur = node.attributes.get(attr_name, "").strip()
        if not cur:
            stem = safe_xml_id(node.node_id)
            suffix = attr_name[3:] if attr_name.startswith("get") else attr_name
            cur = f"Get_{stem}_{suffix}"
        stub = generate_dynamic_callback_stub(attr_name, cur, node.label or node.node_id)
        show_vba_stub_dialog(
            self.studio,
            stub,
            node_label=f"{node.display_text()} ({attr_name})",
            on_open_macro_manager=lambda: self.studio.open_macro_manager(node),
        )

    def _open_control_stub(self, node: RibbonNode, attr_name: str) -> None:
        cur = node.attributes.get(attr_name, "").strip()
        if not cur:
            stem = safe_xml_id(node.node_id)
            cur = f"On_{stem}_Change" if attr_name == "onChange" else f"On_{stem}"
        stub = generate_callback_stub(cur, node.node_type, node.label or node.node_id)
        show_vba_stub_dialog(
            self.studio,
            stub,
            node_label=f"{node.display_text()} ({attr_name})",
            on_open_macro_manager=lambda: self.studio.open_macro_manager(node),
        )

    def _populate_node(self, row_idx: int, node: RibbonNode) -> int:
        studio = self.studio
        is_builtin_tab = node.node_type == "tab" and "idMso" in node.attributes
        locked_id_attr = next((a for a in ("idMso", "idQ") if a in node.attributes), None)

        # ---- Identity -----------------------------------------------------
        row_idx = self._add_section(row_idx, "Identity")
        row_idx = self._add_readonly_row(
            row_idx,
            "Type",
            lambda: (
                ""
                if (n := self._active_node) is None
                else f"{node_title(n.node_type)} (Built-in)"
                if "idMso" in n.attributes
                else f"{node_title(n.node_type)} (Qualified)"
                if "idQ" in n.attributes
                else node_title(n.node_type)
            ),
        )
        if locked_id_attr:
            row_idx = self._add_readonly_row(
                row_idx,
                locked_id_attr,
                lambda a=locked_id_attr: (
                    "" if (n := self._active_node) is None else n.attributes.get(a, "")
                ),
                tooltip=f"Built-in/qualified Office identifier ({locked_id_attr})",
            )
        else:
            row_idx = self._add_entry_row(
                row_idx,
                "XML ID",
                lambda: "" if (n := self._active_node) is None else n.node_id,
                lambda val: bool(
                    (n := self._active_node) is not None and studio.apply_node_id(n, val)
                ),
                tooltip="Unique RibbonX control ID (id=...)",
            )

        # ---- Appearance ---------------------------------------------------
        if node.node_type not in ("separator", "menuSeparator"):
            has_appearance = (
                not is_builtin_tab
                or node.node_type in _SIZE_NODE_TYPES
                or node.node_type in _DISPLAY_OPT_NODE_TYPES
                or node.node_type in _SIZESTRING_NODE_TYPES
                or node.node_type == "dropDown"
            )
            if has_appearance:
                row_idx = self._add_section(row_idx, "Appearance")
            if not is_builtin_tab:
                row_idx = self._add_entry_row(
                    row_idx,
                    "Label",
                    lambda: "" if (n := self._active_node) is None else n.label,
                    lambda val: bool(
                        (n := self._active_node) is not None and studio.apply_node_label(n, val)
                    ),
                    tooltip="Display label on the Ribbon (leave blank when getLabel is used)",
                )
            if node.node_type not in ("tab", "item"):
                row_idx = self._add_entry_row(
                    row_idx,
                    "Supertip",
                    lambda: (
                        ""
                        if (n := self._active_node) is None
                        else n.attributes.get("supertip", "")
                    ),
                    lambda val: bool(
                        (n := self._active_node) is not None
                        and studio.apply_node_attr(n, "supertip", val)
                    ),
                    tooltip="Rich tooltip description shown when hovering in Office",
                )
            if node.node_type in _SIZE_NODE_TYPES:
                row_idx = self._add_combobox_row(
                    row_idx,
                    "Size",
                    lambda: ["normal", "large"],
                    lambda: (
                        "normal"
                        if (n := self._active_node) is None
                        or n.attributes.get("size", "normal").lower() not in ("normal", "large")
                        else n.attributes.get("size", "normal").lower()
                    ),
                    lambda val: bool(
                        (n := self._active_node) is not None
                        and studio.apply_node_attr(n, "size", val)
                    ),
                    tooltip="Button/Menu size on Ribbon (normal = small 16px, large = 32px)",
                )
            if node.node_type in _DISPLAY_OPT_NODE_TYPES:
                row_idx = self._add_combobox_row(
                    row_idx,
                    "Show Label",
                    lambda: ["true", "false"],
                    lambda: (
                        "true"
                        if (n := self._active_node) is None
                        or n.attributes.get("showLabel", "true").lower() != "false"
                        else "false"
                    ),
                    lambda val: bool(
                        (n := self._active_node) is not None
                        and studio.apply_node_attr(
                            n, "showLabel", "false" if val == "false" else "true"
                        )
                    ),
                    tooltip="Whether the control's label text is shown on the Ribbon",
                )
                row_idx = self._add_combobox_row(
                    row_idx,
                    "Show Icon",
                    lambda: ["true", "false"],
                    lambda: (
                        "true"
                        if (n := self._active_node) is None
                        or n.attributes.get("showImage", "true").lower() != "false"
                        else "false"
                    ),
                    lambda val: bool(
                        (n := self._active_node) is not None
                        and studio.apply_node_attr(
                            n, "showImage", "false" if val == "false" else "true"
                        )
                    ),
                    tooltip="Whether the control's icon is shown on the Ribbon",
                )
            if node.node_type in _SIZESTRING_NODE_TYPES:
                row_idx = self._add_entry_row(
                    row_idx,
                    "sizeString",
                    lambda: (
                        ""
                        if (n := self._active_node) is None
                        else n.attributes.get("sizeString", "")
                    ),
                    lambda val: bool(
                        (n := self._active_node) is not None
                        and studio.apply_node_attr(n, "sizeString", val)
                    ),
                    tooltip="Sample width string determining control width (e.g. WWWWWWWW)",
                )
            if node.node_type == "dropDown":
                row_idx = self._add_action_row(
                    row_idx,
                    "Items",
                    value_fn=lambda: (
                        f"{len(n.children)} item(s)"
                        if (n := self._active_node) is not None
                        else "0 item(s)"
                    ),
                    actions=[
                        (
                            "Manage...",
                            lambda: (
                                (n := self._active_node) is not None
                                and (studio.select_node_in_tree(n), studio.on_ctx_manage_items())
                            ),
                            "Add or remove DropDown <item> options",
                        ),
                    ],
                    tooltip="Option items inside this DropDown",
                )

        # ---- Position (Custom Tab or Group in Built-in Tab) ---------------
        show_pos = (node.node_type == "tab" and not is_builtin_tab) or (
            node.node_type == "group"
            and node.parent is not None
            and "idMso" in node.parent.attributes
        )
        if show_pos:
            row_idx = self._add_section(row_idx, "Position")
            align_labels = {
                "end": "End (default)",
                "insertAfterMso": "After (insertAfterMso)",
                "insertBeforeMso": "Before (insertBeforeMso)",
            }
            align_by_label = {v: k for k, v in align_labels.items()}

            def _cur_align(n: RibbonNode | None = None) -> str:
                target = n if n is not None else self._active_node
                if target is None:
                    return "end"
                if "insertAfterMso" in target.attributes:
                    return "insertAfterMso"
                if "insertBeforeMso" in target.attributes:
                    return "insertBeforeMso"
                return "end"

            def _set_align(chosen_lbl: str) -> bool:
                n = self._active_node
                if n is None:
                    return False
                mode = align_by_label.get(chosen_lbl, "end")
                if mode == "end":
                    return studio.apply_node_position(n, None, "")
                targets = (
                    studio.builtin_tabs()
                    if n.node_type == "tab"
                    else studio.builtin_groups_of(n.parent)
                )
                cur_t = n.attributes.get("insertAfterMso") or n.attributes.get("insertBeforeMso", "")
                default_t = cur_t or (targets[0][0] if targets else "TabHome")
                return studio.apply_node_position(n, mode, default_t)

            row_idx = self._add_combobox_row(
                row_idx,
                "Align",
                lambda: list(align_labels.values()),
                lambda: align_labels[_cur_align()],
                _set_align,
                tooltip="Placement relative to built-in Office tabs/groups",
            )

            if _cur_align(node) != "end":
                def _target_choices() -> list[str]:
                    n = self._active_node
                    if n is None:
                        return []
                    if n.node_type == "tab":
                        return [f"{tid} — {lbl}" for tid, lbl, _g in studio.builtin_tabs()]
                    return [f"{gid} — {lbl}" for gid, lbl in studio.builtin_groups_of(n.parent)]

                def _cur_target_display() -> str:
                    n = self._active_node
                    if n is None:
                        return ""
                    raw = (
                        n.attributes.get("insertAfterMso")
                        or n.attributes.get("insertBeforeMso")
                        or ""
                    )
                    for item in _target_choices():
                        if item.startswith(f"{raw} — "):
                            return item
                    return raw

                def _commit_target(text: str) -> bool:
                    n = self._active_node
                    if n is None:
                        return False
                    raw = text.split(" — ", 1)[0].strip()
                    mode = _cur_align(n)
                    if mode == "end":
                        return True
                    return studio.apply_node_position(n, mode, raw)

                row_idx = self._add_combobox_row(
                    row_idx,
                    "Target ID",
                    _target_choices,
                    _cur_target_display,
                    _commit_target,
                    editable=True,
                    tooltip="Built-in Office idMso target (select or type custom idMso)",
                )

        # ---- Icon ---------------------------------------------------------
        if node.node_type in _ICON_NODE_TYPES:
            row_idx = self._add_section(row_idx, "Icon")
            row_idx = self._add_entry_row(
                row_idx,
                "imageMso",
                lambda: (
                    "" if (n := self._active_node) is None else n.attributes.get("imageMso", "")
                ),
                lambda val: bool(
                    (n := self._active_node) is not None
                    and (
                        studio.apply_node_icon_mso(n, val)
                        if val.strip()
                        else studio.clear_node_icon(n)
                    )
                ),
                tooltip="Built-in Office icon name (clear text or set custom PNG image to remove)",
                actions=[
                    (
                        "...",
                        lambda: (
                            (n := self._active_node) is not None
                            and (studio.select_node_in_tree(n), studio.on_ctx_open_icon_picker())
                        ),
                        "Browse 200+ preset Office imageMso icons",
                    ),
                ],
            )
            row_idx = self._add_combobox_row(
                row_idx,
                "image (PNG)",
                lambda: sorted(studio.custom_icons.keys()),
                lambda: "" if (n := self._active_node) is None else n.attributes.get("image", ""),
                lambda val: bool(
                    (n := self._active_node) is not None
                    and (
                        studio.apply_node_custom_image(n, val)
                        if val.strip()
                        else studio.clear_node_icon(n)
                    )
                ),
                editable=True,
                tooltip="Registered custom PNG icon ID (clears imageMso if set)",
                actions=[
                    (
                        "...",
                        lambda: studio.on_open_custom_icons(),
                        "Open Custom PNG Icon Manager",
                    ),
                ],
            )

        # ---- Callbacks ----------------------------------------------------
        if node.node_type not in _NO_CALLBACK_NODE_TYPES:
            row_idx = self._add_section(row_idx, "Callbacks")
            if node.node_type in MACRO_CONTROL_TYPES:
                attr_key = macro_attr_key(node.node_type)
                row_idx = self._add_entry_row(
                    row_idx,
                    attr_key,
                    lambda k=attr_key: (
                        "" if (n := self._active_node) is None else n.attributes.get(k, "")
                    ),
                    lambda val: bool(
                        (n := self._active_node) is not None and studio.apply_node_macro(n, val)
                    ),
                    tooltip="VBA callback Sub called when user interacts with this control",
                    actions=[
                        (
                            "Stub",
                            lambda k=attr_key: (
                                (n := self._active_node) is not None
                                and self._open_control_stub(n, k)
                            ),
                            f"Preview / copy VBA callback stub for {attr_key}",
                        ),
                    ],
                )

            dyn_attrs = ["getEnabled", "getVisible", "getLabel"]
            if node.node_type in ("checkBox", "toggleButton"):
                dyn_attrs.append("getPressed")
            for d_attr in dyn_attrs:
                row_idx = self._add_entry_row(
                    row_idx,
                    d_attr,
                    lambda a=d_attr: (
                        "" if (n := self._active_node) is None else n.attributes.get(a, "")
                    ),
                    lambda val, a=d_attr: bool(
                        (n := self._active_node) is not None
                        and studio.apply_node_dynamic_callback(n, a, val, show_stub=False)
                    ),
                    tooltip=f"Dynamic RibbonX callback `{d_attr}` returning value at runtime",
                    actions=[
                        (
                            "Stub",
                            lambda a=d_attr: (
                                (n := self._active_node) is not None
                                and self._open_dynamic_stub(n, a)
                            ),
                            f"Preview / copy VBA callback stub for {d_attr}",
                        ),
                    ],
                )

        return row_idx
