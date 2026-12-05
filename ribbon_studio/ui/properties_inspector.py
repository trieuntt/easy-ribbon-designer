"""
Dockable two-column Properties Inspector for direct viewing and editing of Ribbon node
attributes, identity, appearance, icons, positioning, and VBA callbacks.
"""

from collections.abc import Callable
import io
import os
import tkinter as tk
from tkinter import ttk
from PIL import Image, ImageTk

from ..config import (
    C_ACCENT,
    C_BG_CARD,
    C_BG_WINDOW,
    C_BORDER,
    C_BORDER_FOCUS,
    C_CHIP_BG,
    C_CHIP_HOVER,
    C_DANGER,
    C_ERROR_BG,
    C_RADIO_SELECTED_BG,
    C_ROW_DIVIDER,
    C_SUCCESS,
    C_SUCCESS_BG,
    C_SURFACE_ALT,
    C_SURFACE_MUTED,
    C_SURFACE_SUBTLE,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_TEXT_SECONDARY,
    C_WARNING,
    C_WARNING_BG,
    FONT_UI_BODY,
    FONT_UI_BODY_BOLD,
    FONT_UI_CAPTION,
    FONT_UI_CAPTION_BOLD,
)
from ..constants import OFFICE_2007_NS, OFFICE_2010_NS
from ..core import analyze_callback_links, generate_callback_stub, generate_dynamic_callback_stub
from ..models import MACRO_CONTROL_TYPES, RibbonNode, macro_attr_key, node_title, safe_xml_id
from .dialogs import show_vba_stub_dialog
from .icons import UIIconVault
from .preview_pane import _mso_icon_key
from .widgets import (
    FlatSelector,
    SmartHoverTooltip,
    bind_flat_entry_box,
    bind_hover,
    create_studio_button,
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
    """Spacious visual property inspector synchronized with the Ribbon Canvas and Explorer Tree."""

    def __init__(self, master, studio) -> None:
        super().__init__(master, bg=C_BG_CARD, highlightthickness=0, cursor="arrow")
        self.studio = studio
        self._active_node: RibbonNode | None = None
        self._preserved_kind: str | None = None
        self._file_selected: bool = False
        self._doc_selected: bool = False
        self._advanced_expanded: bool = False
        self._rendered_key: tuple | None = None
        self._loading = False
        self._pending_commits: list[Callable[[], None]] = []
        self._field_updaters: list[Callable[[bool], None]] = []
        self._icon_preview_photo: ImageTk.PhotoImage | None = None
        self._pools: dict[str, list[dict]] = {
            "section": [],
            "collapsible": [],
            "readonly": [],
            "action": [],
            "entry": [],
            "selector_ro": [],
            "selector_edit": [],
            "size_toggle": [],
            "icon_card": [],
            "status_pill": [],
        }
        self._pool_cursors: dict[str, int] = {k: 0 for k in self._pools}

        self._build_ui()
        self.bind("<Destroy>", self._on_destroy)
        self.refresh(force=True)

    def _on_destroy(self, event=None) -> None:
        if event is not None and event.widget is not self:
            return
        if hasattr(self, "_tooltip"):
            self._tooltip.hide()

    def is_advanced_expanded(self) -> bool:
        return self._advanced_expanded

    def set_advanced_expanded(self, expanded: bool) -> None:
        val = bool(expanded)
        if val != self._advanced_expanded:
            self._advanced_expanded = val
            self.refresh(force=True)

    def breadcrumb_text(self) -> str:
        return str(self.lbl_target.cget("text"))

    def set_size_value(self, size: str) -> bool:
        node = self._active_node
        if node is None:
            return False
        norm = "large" if str(size).lower() == "large" else "normal"
        ok = bool(self.studio.apply_node_attr(node, "size", norm))
        if ok:
            self.refresh()
        return ok

    def _new_grid_frame(self) -> tk.Frame:
        frame = tk.Frame(self.canvas, bg=_ROW_DIVIDER, cursor="arrow")
        frame.columnconfigure(0, minsize=120, weight=0)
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
        # Contextual header bar: Node Icon + Breadcrumb on left, Quick Action chips on right
        self.header = tk.Frame(self, bg=C_SURFACE_SUBTLE, padx=10, pady=6, cursor="arrow")
        self.header.pack(side="top", fill="x")
        tk.Frame(self, bg=C_BORDER, height=1).pack(side="top", fill="x")

        self._hdr_icon = tk.Label(self.header, bg=C_SURFACE_SUBTLE)
        self._hdr_icon.pack(side="left", padx=(0, 6))

        self.lbl_target = tk.Label(
            self.header,
            text="Select an item on the Ribbon or Structure tree to edit",
            font=FONT_UI_BODY_BOLD,
            bg=C_SURFACE_SUBTLE,
            fg=C_TEXT_PRIMARY,
            anchor="w",
            cursor="arrow",
        )
        self.lbl_target.pack(side="left", fill="x", expand=True)

        self._quick_actions = tk.Frame(self.header, bg=C_SURFACE_SUBTLE)
        icons = getattr(self.studio, "ui_icons", {})
        disabled_icons = getattr(self.studio, "ui_disabled_icons", {})
        self._qa_up = create_studio_button(
            self._quick_actions,
            "",
            lambda: self.studio.on_move_up() if hasattr(self.studio, "on_move_up") else None,
            variant="chip",
            icon=icons.get("move_up"),
            disabled_icon=disabled_icons.get("move_up"),
            tooltip="Move Up (Alt+Up)",
        )
        self._qa_up.pack(side="left", padx=(0, 4))
        self._qa_down = create_studio_button(
            self._quick_actions,
            "",
            lambda: self.studio.on_move_down() if hasattr(self.studio, "on_move_down") else None,
            variant="chip",
            icon=icons.get("move_down"),
            disabled_icon=disabled_icons.get("move_down"),
            tooltip="Move Down (Alt+Down)",
        )
        self._qa_down.pack(side="left", padx=(0, 6))
        self._qa_dup = create_studio_button(
            self._quick_actions,
            "Duplicate",
            lambda: self.studio.on_duplicate_node() if hasattr(self.studio, "on_duplicate_node") else None,
            variant="chip",
            icon=icons.get("copy"),
            disabled_icon=disabled_icons.get("copy"),
            tooltip="Duplicate control (Ctrl+D)",
        )
        self._qa_dup.pack(side="left", padx=(0, 6))
        self._qa_del = create_studio_button(
            self._quick_actions,
            "Delete",
            lambda: self.studio.on_ctx_delete() if hasattr(self.studio, "on_ctx_delete") else None,
            variant="danger_subtle",
            icon=icons.get("delete"),
            disabled_icon=disabled_icons.get("delete"),
            tooltip="Delete control (Del)",
        )
        self._qa_del.pack(side="left")

        self.card = tk.Frame(
            self,
            bg=C_BG_CARD,
            highlightthickness=0,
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

        self.grid_frame = self._new_grid_frame()
        self._win_id = self.canvas.create_window((0, 0), window=self.grid_frame, anchor="nw")

        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self._bind_mousewheel(self.card)
        self._bind_mousewheel(self.canvas)

    def _sync_scrollbar_visibility(self) -> None:
        bbox = self.canvas.bbox("all")
        content_h = (bbox[3] - bbox[1]) if bbox else 0
        view_h = self.canvas.winfo_height()
        needs = view_h > 1 and content_h > view_h + 2
        if needs:
            if not self.scrollbar.winfo_manager():
                self.scrollbar.pack(side="right", fill="y")
        else:
            if self.scrollbar.winfo_manager():
                self.scrollbar.pack_forget()

    def _on_inner_configure(self, event=None) -> None:
        if event is not None and event.widget is not self.grid_frame:
            return
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        self._sync_scrollbar_visibility()

    def _on_canvas_configure(self, event) -> None:
        self.canvas.itemconfigure(self._win_id, width=max(1, event.width))
        self._sync_scrollbar_visibility()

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
            self._advanced_expanded,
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

    def _build_breadcrumb(self, node: RibbonNode) -> str:
        chain: list[str] = []
        cur: RibbonNode | None = node
        while cur is not None and cur.node_type != "root":
            name = cur.label or cur.attributes.get("idMso") or cur.node_id
            chain.append(name)
            cur = cur.parent
        chain.reverse()
        return " › ".join(chain) if chain else node_title(node.node_type)

    def _update_header(self, node: RibbonNode | None) -> None:
        icons = getattr(self.studio, "ui_icons", {})
        if getattr(self.studio, "work_copy", None) is None:
            txt = "Open an Office document to inspect and edit Ribbon properties"
            ico = icons.get("open_file", "")
            show_qa = False
        elif node is not None:
            txt = f"{node_title(node.node_type)}: {self._build_breadcrumb(node)}"
            key_map = {
                "tab": "tab_builtin" if "idMso" in node.attributes else "tab",
                "group": "group",
                "button": "button",
                "dropDown": "dropdown",
                "editBox": "editbox",
                "checkBox": "checkbox",
                "toggleButton": "togglebutton",
                "menu": "menu",
                "separator": "separator",
                "menuSeparator": "separator",
                "item": "item",
            }
            ico = icons.get(key_map.get(node.node_type, "button"), "")
            show_qa = True
        elif self._file_selected:
            fname = os.path.basename(getattr(self.studio, "output_path", "") or "") or "No File"
            txt = f"Office File: {fname}"
            host = self.studio._office_host() if hasattr(self.studio, "_office_host") else "excel"
            ico = icons.get(f"office_{host}", "")
            show_qa = False
        elif self._doc_selected:
            txt = "Ribbon Design Settings"
            ico = icons.get("shield", "")
            show_qa = False
        elif self._preserved_kind:
            txt = f"Preserved Advanced Block: <{self._preserved_kind}>"
            ico = icons.get("shield", "")
            show_qa = False
        else:
            txt = "Select an item on the Ribbon or Structure tree to edit"
            ico = icons.get("group", "")
            show_qa = False

        if self.lbl_target.cget("text") != txt:
            self.lbl_target.config(text=txt)
        self._hdr_icon.config(image=ico)

        if show_qa:
            if not self._quick_actions.winfo_manager():
                self._quick_actions.pack(side="right", padx=(8, 0))
            builtin_tab = node is not None and node.node_type == "tab" and "idMso" in node.attributes
            self._qa_dup.config(state="disabled" if builtin_tab else "normal")
        else:
            if self._quick_actions.winfo_manager():
                self._quick_actions.pack_forget()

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
    # Pure-GUI Visual Row Builders (Size Toggle, Icon Card, Status Pill, Collapsible Section)
    # ------------------------------------------------------------------
    def _add_collapsible_section(
        self,
        row_idx: int,
        title: str,
        expanded: bool,
        on_toggle: Callable[[], None],
    ) -> int:
        def _create() -> dict:
            state: dict[str, object] = {"cmd": None}
            lbl = tk.Label(
                self.grid_frame,
                text="",
                font=("Segoe UI", 8, "bold"),
                bg=_SECTION_BG,
                fg=C_TEXT_PRIMARY,
                anchor="w",
                padx=10,
                pady=5,
                cursor="hand2",
            )
            lbl.bind("<Button-1>", lambda _e, s=state: s["cmd"]() if callable(s["cmd"]) else None)
            lbl.bind("<Enter>", lambda _e, w=lbl: w.configure(bg=C_CHIP_BG))
            lbl.bind("<Leave>", lambda _e, w=lbl: w.configure(bg=_SECTION_BG))
            self._bind_mousewheel(lbl)
            return {
                "lbl": lbl,
                "state": state,
                "hide": lambda l=lbl: (l.grid_remove(), l.config(text="")),
            }

        slot = self._acquire_slot("collapsible", _create)
        slot["state"]["cmd"] = on_toggle
        arrow = "▾" if expanded else "▸"
        slot["lbl"].config(text=f"{arrow}  {title.upper()}")
        slot["lbl"].grid(
            row=row_idx,
            column=0,
            columnspan=2,
            sticky="ew",
            pady=(4 if row_idx > 0 else 0, 1),
        )
        return row_idx + 1

    def _add_size_toggle_row(
        self,
        row_idx: int,
        name: str,
        value_fn: Callable[[], str],
        on_select: Callable[[str], bool],
        tooltip: str = "",
    ) -> int:
        def _create() -> dict:
            name_lbl, tip_holder = self._make_name_cell_pair()
            cell = tk.Frame(self.grid_frame, bg=C_BG_CARD, padx=8, pady=4)
            self._bind_mousewheel(cell)
            state: dict[str, object] = {"val_fn": None, "on_select": None}

            group = tk.Frame(
                cell, bg=C_SURFACE_SUBTLE, highlightbackground=C_BORDER, highlightthickness=1, padx=2, pady=2
            )
            group.pack(side="left")

            btn_large = tk.Label(
                group, text="Large (32px)", font=FONT_UI_CAPTION_BOLD, padx=10, pady=3, cursor="hand2"
            )
            btn_normal = tk.Label(
                group, text="Normal (16px)", font=FONT_UI_CAPTION_BOLD, padx=10, pady=3, cursor="hand2"
            )
            btn_large.pack(side="left", padx=(0, 2))
            btn_normal.pack(side="left")

            def _apply_visual(cur: str) -> None:
                is_large = cur == "large"
                btn_large.configure(
                    bg=C_ACCENT if is_large else C_SURFACE_SUBTLE,
                    fg="#ffffff" if is_large else C_TEXT_SECONDARY,
                )
                btn_normal.configure(
                    bg=C_ACCENT if not is_large else C_SURFACE_SUBTLE,
                    fg="#ffffff" if not is_large else C_TEXT_SECONDARY,
                )

            def _refresh(_node_changed: bool = False) -> None:
                fn = state["val_fn"]
                if callable(fn):
                    _apply_visual(fn())

            def _pick(choice: str) -> None:
                cb = state["on_select"]
                if callable(cb) and cb(choice):
                    _apply_visual(choice)

            btn_large.bind("<Button-1>", lambda _e: _pick("large"))
            btn_normal.bind("<Button-1>", lambda _e: _pick("normal"))
            for w in (group, btn_large, btn_normal):
                self._bind_mousewheel(w)

            return {
                "name_lbl": name_lbl,
                "tip_holder": tip_holder,
                "cell": cell,
                "state": state,
                "refresh": _refresh,
                "hide": lambda nl=name_lbl, c=cell: (nl.grid_remove(), c.grid_remove()),
            }

        slot = self._acquire_slot("size_toggle", _create)
        slot["name_lbl"].config(text=name)
        slot["tip_holder"]["tip"] = tooltip
        slot["state"]["val_fn"] = value_fn
        slot["state"]["on_select"] = on_select
        slot["refresh"](True)
        slot["name_lbl"].grid(row=row_idx, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
        slot["cell"].grid(row=row_idx, column=1, sticky="nsew", pady=(0, 1))
        self._field_updaters.append(slot["refresh"])
        return row_idx + 1

    def _add_icon_card_row(
        self,
        row_idx: int,
        name: str,
        node_fn: Callable[[], RibbonNode | None],
        tooltip: str = "",
    ) -> int:
        def _create() -> dict:
            name_lbl, tip_holder = self._make_name_cell_pair()
            cell = tk.Frame(self.grid_frame, bg=C_BG_CARD, padx=8, pady=5)
            self._bind_mousewheel(cell)
            state: dict[str, object] = {"node_fn": None}

            preview_box = tk.Frame(
                cell,
                bg=C_SURFACE_SUBTLE,
                highlightbackground=C_BORDER,
                highlightthickness=1,
                width=40,
                height=40,
            )
            preview_box.pack_propagate(False)
            preview_box.pack(side="left", padx=(0, 10))
            preview_lbl = tk.Label(preview_box, bg=C_SURFACE_SUBTLE)
            preview_lbl.place(relx=0.5, rely=0.5, anchor="center")

            right = tk.Frame(cell, bg=C_BG_CARD)
            right.pack(side="left", fill="x", expand=True)
            lbl_info = tk.Label(
                right, text="No icon", font=FONT_UI_BODY, bg=C_BG_CARD, fg=C_TEXT_PRIMARY, anchor="w"
            )
            lbl_info.pack(fill="x")
            btn_row = tk.Frame(right, bg=C_BG_CARD)
            btn_row.pack(fill="x", pady=(4, 0))

            chip_pool: list[dict] = []

            def _refresh(_node_changed: bool = False) -> None:
                fn = state["node_fn"]
                node = fn() if callable(fn) else None
                if node is None:
                    return
                custom_id = node.attributes.get("image", "").strip()
                mso_name = node.attributes.get("imageMso", "").strip()
                photo = None
                if custom_id and custom_id in self.studio.custom_icons:
                    try:
                        img = Image.open(io.BytesIO(self.studio.custom_icons[custom_id])).convert("RGBA")
                        img = img.resize((32, 32), Image.Resampling.LANCZOS)
                        photo = ImageTk.PhotoImage(img)
                    except Exception:
                        photo = None
                    lbl_info.config(text=f"Custom PNG: {custom_id}", fg=C_TEXT_PRIMARY)
                elif custom_id:
                    lbl_info.config(text=f"Missing PNG: {custom_id}", fg=C_DANGER)
                elif mso_name:
                    vault_key = _mso_icon_key(mso_name) or "image"
                    photo = UIIconVault.get_photos(32, master=self).get(vault_key)
                    lbl_info.config(text=f"Built-in: {mso_name}", fg=C_TEXT_PRIMARY)
                else:
                    photo = UIIconVault.get_photos(32, master=self).get("button")
                    lbl_info.config(text="Default (no icon assigned)", fg=C_TEXT_MUTED)
                self._icon_preview_photo = photo
                preview_lbl.config(image=photo if photo is not None else "")

                actions: list[tuple[str, Callable[[], None], str]] = [
                    (
                        "Built-in Icon...",
                        lambda: (
                            (n := self._active_node) is not None
                            and (self.studio.select_node_in_tree(n), self.studio.on_ctx_open_icon_picker())
                        ),
                        "Choose from 200+ built-in Office icons",
                    ),
                    (
                        "Custom PNG...",
                        lambda: self.studio.on_open_custom_icons(),
                        "Manage or assign custom PNG icons",
                    ),
                ]
                if custom_id or mso_name:
                    actions.append(
                        (
                            "Clear",
                            lambda: (
                                (n := self._active_node) is not None
                                and self.studio.clear_node_icon(n)
                                and self.refresh()
                            ),
                            "Remove icon from this control",
                        )
                    )
                self._sync_chips(btn_row, chip_pool, actions, pad_first=0)

            for w in (preview_box, preview_lbl, right, lbl_info, btn_row):
                self._bind_mousewheel(w)

            return {
                "name_lbl": name_lbl,
                "tip_holder": tip_holder,
                "cell": cell,
                "state": state,
                "refresh": _refresh,
                "hide": lambda nl=name_lbl, c=cell: (nl.grid_remove(), c.grid_remove()),
            }

        slot = self._acquire_slot("icon_card", _create)
        slot["name_lbl"].config(text=name)
        slot["tip_holder"]["tip"] = tooltip
        slot["state"]["node_fn"] = node_fn
        slot["refresh"](True)
        slot["name_lbl"].grid(row=row_idx, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
        slot["cell"].grid(row=row_idx, column=1, sticky="nsew", pady=(0, 1))
        self._field_updaters.append(slot["refresh"])
        return row_idx + 1

    def _add_status_pill_row(
        self,
        row_idx: int,
        name: str,
        status_fn: Callable[[], tuple[str, str]],
        actions: list[tuple[str, Callable[[], None], str]] | None = None,
        tooltip: str = "",
    ) -> int:
        level_styles = {
            "success": (C_SUCCESS, C_SUCCESS_BG),
            "warning": (C_WARNING, C_WARNING_BG),
            "error": (C_DANGER, C_ERROR_BG),
            "idle": (C_TEXT_MUTED, C_SURFACE_SUBTLE),
        }

        def _create() -> dict:
            name_lbl, tip_holder = self._make_name_cell_pair()
            cell = tk.Frame(self.grid_frame, bg=C_BG_CARD, padx=8, pady=4)
            self._bind_mousewheel(cell)
            state: dict[str, object] = {"fn": None}
            pill = tk.Label(
                cell,
                text="",
                font=FONT_UI_CAPTION_BOLD,
                padx=8,
                pady=2,
                highlightthickness=1,
            )
            pill.pack(side="left")
            chip_pool: list[dict] = []
            self._bind_mousewheel(pill)

            def _refresh(_node_changed: bool = False) -> None:
                fn = state["fn"]
                if not callable(fn):
                    return
                text, level = fn()
                fg, bg = level_styles.get(level, level_styles["idle"])
                pill.config(text=text, fg=fg, bg=bg, highlightbackground=fg if level != "idle" else C_BORDER)

            return {
                "name_lbl": name_lbl,
                "tip_holder": tip_holder,
                "cell": cell,
                "state": state,
                "chip_pool": chip_pool,
                "refresh": _refresh,
                "hide": lambda nl=name_lbl, c=cell: (nl.grid_remove(), c.grid_remove()),
            }

        slot = self._acquire_slot("status_pill", _create)
        slot["name_lbl"].config(text=name)
        slot["tip_holder"]["tip"] = tooltip
        slot["state"]["fn"] = status_fn
        slot["refresh"](True)
        self._sync_chips(slot["cell"], slot["chip_pool"], actions, pad_first=8)
        slot["name_lbl"].grid(row=row_idx, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
        slot["cell"].grid(row=row_idx, column=1, sticky="nsew", pady=(0, 1))
        self._field_updaters.append(slot["refresh"])
        return row_idx + 1

    # ------------------------------------------------------------------
    # Node-specific inspector layouts
    # ------------------------------------------------------------------
    def _populate_preserved(self, row_idx: int, block_name: str) -> int:
        row_idx = self._add_section(row_idx, "Preserved Advanced Block")
        row_idx = self._add_readonly_row(row_idx, "Block", lambda b=block_name: f"<{b}>")
        row_idx = self._add_readonly_row(
            row_idx,
            "Status",
            lambda: "Preserved automatically on Save (lossless round-trip)",
            muted=True,
        )
        return self._add_action_row(
            row_idx,
            "Exchange",
            actions=[
                (
                    "Export XML...",
                    lambda: self.studio.on_export_xml_file() if hasattr(self.studio, "on_export_xml_file") else None,
                    "Export full CustomUI XML file for external inspection",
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
        # Unified Document & Ribbon Settings view (no redundant wrapper node needed in Explorer)
        row_idx = self._populate_document_root(row_idx)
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

        row_idx = self._add_section(row_idx, "Ribbon Design")
        row_idx = self._add_readonly_row(row_idx, "Summary", self._ribbon_summary_text, muted=True)
        row_idx = self._add_combobox_row(
            row_idx,
            "Start From Scratch",
            lambda: ["false", "true"],
            lambda: (
                "true"
                if studio.ribbon_model.preserved_blocks.get("ribbon_attribs", {})
                .get("startFromScratch", "false")
                .lower()
                == "true"
                else "false"
            ),
            lambda val: self._set_start_from_scratch(val == "true"),
            tooltip="Hide all built-in Office tabs and show only your custom tabs",
        )
        row_idx = self._add_entry_row(
            row_idx,
            "onLoad Callback",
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
        row_idx = self._add_combobox_row(
            row_idx,
            "Compatibility",
            lambda: list(_SCHEMA_LABELS.values()),
            lambda: _SCHEMA_LABELS.get(studio._xml_namespace, _SCHEMA_LABELS[OFFICE_2010_NS]),
            lambda chosen: self._change_schema(_SCHEMA_BY_LABEL.get(chosen, OFFICE_2010_NS)),
            tooltip="Target Office Ribbon compatibility standard (2010+ or 2007)",
        )
        return row_idx

    def _set_start_from_scratch(self, enabled: bool) -> bool:
        if hasattr(self.studio, "apply_start_from_scratch"):
            return bool(self.studio.apply_start_from_scratch(enabled))
        rib_attrs = self.studio.ribbon_model.preserved_blocks.setdefault("ribbon_attribs", {})
        if enabled:
            rib_attrs["startFromScratch"] = "true"
        else:
            rib_attrs.pop("startFromScratch", None)
        if hasattr(self.studio, "notify_model_changed"):
            self.studio.notify_model_changed()
        return True

    def _change_schema(self, target_ns: str) -> bool:
        if hasattr(self.studio, "on_switch_xml_version"):
            return bool(self.studio.on_switch_xml_version(target_ns))
        return False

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

    def _vba_link_status(self, node: RibbonNode | None) -> tuple[str, str]:
        if node is None or node.node_type not in MACRO_CONTROL_TYPES:
            return ("Not applicable", "idle")
        attr_key = macro_attr_key(node.node_type)
        macro = (node.attributes.get(attr_key) or "").strip()
        if not macro:
            return ("No macro assigned", "idle")
        snap = getattr(self.studio, "vba_snapshot", None)
        if snap is None:
            return (f"Assigned: {macro} (scan VBA to verify)", "idle")
        report = analyze_callback_links([(macro, node.label or node.node_id, node.node_type)], snap)
        if report.missing:
            return (f"Missing in VBA: {macro}", "warning")
        if report.incompatible:
            return (f"Signature needs IRibbonControl: {macro}", "warning")
        return (f"Linked & Signature OK: {macro}", "success")

    def _populate_node(self, row_idx: int, node: RibbonNode) -> int:
        studio = self.studio
        is_builtin_tab = node.node_type == "tab" and "idMso" in node.attributes
        locked_id_attr = next((a for a in ("idMso", "idQ") if a in node.attributes), None)

        # ---- 1. Visual Appearance (Primary, Easy-First) -------------------
        if node.node_type not in ("separator", "menuSeparator"):
            row_idx = self._add_section(row_idx, "Appearance")
            if not is_builtin_tab:
                row_idx = self._add_entry_row(
                    row_idx,
                    "Label",
                    lambda: "" if (n := self._active_node) is None else n.label,
                    lambda val: bool(
                        (n := self._active_node) is not None and studio.apply_node_label(n, val)
                    ),
                    tooltip="Display label shown on the Ribbon",
                )
            if node.node_type in _SIZE_NODE_TYPES:
                row_idx = self._add_size_toggle_row(
                    row_idx,
                    "Size",
                    lambda: (
                        "large"
                        if (n := self._active_node) is not None
                        and n.attributes.get("size", "normal").lower() == "large"
                        else "normal"
                    ),
                    lambda val: self.set_size_value(val),
                    tooltip="Large (32px tall button) or Normal (16px compact row)",
                )
            if node.node_type in _ICON_NODE_TYPES:
                row_idx = self._add_icon_card_row(
                    row_idx,
                    "Icon",
                    lambda: self._active_node,
                    tooltip="Pick a built-in Office icon or a custom PNG icon",
                )
            if node.node_type not in ("tab", "item"):
                row_idx = self._add_entry_row(
                    row_idx,
                    "Tooltip",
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
                            "Manage Items...",
                            lambda: (
                                (n := self._active_node) is not None
                                and (studio.select_node_in_tree(n), studio.on_ctx_manage_items())
                            ),
                            "Add or remove DropDown options",
                        ),
                    ],
                    tooltip="Option items inside this DropDown",
                )

        # ---- 2. Action & VBA Macro (Primary for interactive controls) -----
        if node.node_type in MACRO_CONTROL_TYPES:
            attr_key = macro_attr_key(node.node_type)
            row_idx = self._add_section(row_idx, "Action & VBA Macro")
            row_idx = self._add_entry_row(
                row_idx,
                "Macro Name",
                lambda k=attr_key: (
                    "" if (n := self._active_node) is None else n.attributes.get(k, "")
                ),
                lambda val: bool(
                    (n := self._active_node) is not None and studio.apply_node_macro(n, val)
                ),
                tooltip=f"VBA Sub called on user interaction ({attr_key})",
                actions=[
                    (
                        "Open VBA Tab",
                        lambda: (
                            (n := self._active_node) is not None and studio.open_macro_manager(n)
                        ),
                        "Open the VBA Macros tab to browse and link Subs",
                    ),
                    (
                        "Copy Stub",
                        lambda k=attr_key: (
                            (n := self._active_node) is not None and self._open_control_stub(n, k)
                        ),
                        f"Preview / copy VBA callback stub for {attr_key}",
                    ),
                ],
            )
            row_idx = self._add_status_pill_row(
                row_idx,
                "VBA Link",
                lambda: self._vba_link_status(self._active_node),
                tooltip="Live status of the assigned VBA Sub from the latest scan",
            )

        # ---- 3. Collapsible Advanced Section (Hidden by default for Easy UX) ----
        row_idx = self._add_collapsible_section(
            row_idx,
            "Advanced (ID, Position, Display & Dynamic Callbacks)",
            self._advanced_expanded,
            lambda: self.set_advanced_expanded(not self._advanced_expanded),
        )
        if not self._advanced_expanded:
            return row_idx

        # Identity / Control ID
        row_idx = self._add_readonly_row(
            row_idx,
            "Control Type",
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
                tooltip=f"Built-in Office identifier ({locked_id_attr})",
            )
        else:
            row_idx = self._add_entry_row(
                row_idx,
                "Control ID",
                lambda: "" if (n := self._active_node) is None else n.node_id,
                lambda val: bool(
                    (n := self._active_node) is not None and studio.apply_node_id(n, val)
                ),
                tooltip="Unique internal Ribbon identifier (auto-generated from Label)",
            )

        # Extra display options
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
                    and studio.apply_node_attr(n, "showLabel", "false" if val == "false" else "true")
                ),
                tooltip="Whether the label text is shown on the Ribbon",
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
                    and studio.apply_node_attr(n, "showImage", "false" if val == "false" else "true")
                ),
                tooltip="Whether the icon is shown on the Ribbon",
            )

        if node.node_type in _SIZESTRING_NODE_TYPES:
            row_idx = self._add_entry_row(
                row_idx,
                "Width Sample",
                lambda: "" if (n := self._active_node) is None else n.attributes.get("sizeString", ""),
                lambda val: bool(
                    (n := self._active_node) is not None and studio.apply_node_attr(n, "sizeString", val)
                ),
                tooltip="Sample string controlling field width (e.g. WWWWWWWW)",
            )

        if node.node_type not in ("separator", "menuSeparator", "item") and not is_builtin_tab:
            row_idx = self._add_entry_row(
                row_idx,
                "KeyTip",
                lambda: "" if (n := self._active_node) is None else n.attributes.get("keytip", ""),
                lambda val: bool(
                    (n := self._active_node) is not None and studio.apply_node_attr(n, "keytip", val)
                ),
                tooltip="Alt-key shortcut hint shown on the Ribbon (1-3 characters)",
            )
            row_idx = self._add_entry_row(
                row_idx,
                "ScreenTip",
                lambda: "" if (n := self._active_node) is None else n.attributes.get("screentip", ""),
                lambda val: bool(
                    (n := self._active_node) is not None and studio.apply_node_attr(n, "screentip", val)
                ),
                tooltip="Bold short heading shown above Tooltip on hover",
            )

        # Position (Custom Tab or Group in Built-in Tab)
        show_pos = (node.node_type == "tab" and not is_builtin_tab) or (
            node.node_type == "group"
            and node.parent is not None
            and "idMso" in node.parent.attributes
        )
        if show_pos:
            align_labels = {
                "end": "End (default)",
                "insertAfterMso": "After Built-in...",
                "insertBeforeMso": "Before Built-in...",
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
                "Position",
                lambda: list(align_labels.values()),
                lambda: align_labels[_cur_align()],
                _set_align,
                tooltip="Placement relative to built-in Office tabs or groups",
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
                    raw = n.attributes.get("insertAfterMso") or n.attributes.get("insertBeforeMso") or ""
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
                    return True if mode == "end" else studio.apply_node_position(n, mode, raw)

                row_idx = self._add_combobox_row(
                    row_idx,
                    "Anchor Target",
                    _target_choices,
                    _cur_target_display,
                    _commit_target,
                    editable=True,
                    tooltip="Built-in Office tab/group to anchor next to",
                )

        # Direct imageMso / Custom PNG text override inside Advanced
        if node.node_type in _ICON_NODE_TYPES:
            row_idx = self._add_entry_row(
                row_idx,
                "imageMso ID",
                lambda: "" if (n := self._active_node) is None else n.attributes.get("imageMso", ""),
                lambda val: bool(
                    (n := self._active_node) is not None
                    and (studio.apply_node_icon_mso(n, val) if val.strip() else studio.clear_node_icon(n))
                ),
                tooltip="Exact Office imageMso identifier",
            )
            row_idx = self._add_combobox_row(
                row_idx,
                "Custom PNG ID",
                lambda: sorted(studio.custom_icons.keys()),
                lambda: "" if (n := self._active_node) is None else n.attributes.get("image", ""),
                lambda val: bool(
                    (n := self._active_node) is not None
                    and (studio.apply_node_custom_image(n, val) if val.strip() else studio.clear_node_icon(n))
                ),
                editable=True,
                tooltip="Registered custom PNG icon ID",
            )

        # Dynamic Callbacks
        if node.node_type not in _NO_CALLBACK_NODE_TYPES:
            dyn_attrs = ["getEnabled", "getVisible", "getLabel"]
            if node.node_type in ("checkBox", "toggleButton"):
                dyn_attrs.append("getPressed")
            for d_attr in dyn_attrs:
                row_idx = self._add_entry_row(
                    row_idx,
                    d_attr,
                    lambda a=d_attr: "" if (n := self._active_node) is None else n.attributes.get(a, ""),
                    lambda val, a=d_attr: bool(
                        (n := self._active_node) is not None
                        and studio.apply_node_dynamic_callback(n, a, val, show_stub=False)
                    ),
                    tooltip=f"Dynamic callback `{d_attr}` evaluated by Office at runtime",
                    actions=[
                        (
                            "Stub",
                            lambda a=d_attr: (
                                (n := self._active_node) is not None and self._open_dynamic_stub(n, a)
                            ),
                            f"Preview / copy VBA stub for {d_attr}",
                        ),
                    ],
                )

        return row_idx
