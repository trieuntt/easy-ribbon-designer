"""
Standalone Native Tkinter/ttk VBA Callback Workbench (`VbaWorkbenchWindow`).

Provides a detachable 2-way XML <-> VBA COM Workbench window matching the native
appearance of `RibbonDesignerStudio` with a clear 3-step workflow:
1. Pick a Ribbon Control (or `customUI`) in the left tree
2. Choose any schema-valid Event (`onAction`, `onChange`, `onLoad`, `getEnabled`, ...)
3. Assign a VBA Sub (`Apply` / `Clear`), then `Update Signature` or `Insert Sub` directly in the file.
"""

from __future__ import annotations

import os
import threading
import tkinter as tk
from tkinter import messagebox, ttk

from ..config import (
    C_BORDER,
    C_DANGER,
    C_FOCUS,
    C_PRIMARY,
    C_SELECT_BG,
    C_SUCCESS,
    C_SURFACE_CODE,
    C_TEXT,
    C_TEXT_MUTED,
    C_TEXT_SECONDARY,
    FONT_CODE,
    FONT_UI,
    FONT_UI_SMALL,
    FONT_UI_TITLE,
)
from ..constants import RE_MACRO_VALID
from ..core.vba_com import (
    DEFAULT_CALLBACK_MODULE,
    CallbackBinding,
    CallbackStatusItem,
    VbaProjectSnapshot,
    VbaSyncOperation,
    allowed_events_for_node,
    analyze_all_callbacks,
    expected_param_clause,
    extract_all_callback_bindings,
    generate_callback_stub_for_binding,
    insert_vba_stub_com,
    read_vba_project_com,
    sync_vba_callbacks_com,
    update_vba_procedure_signature_com,
)
from ..models.ribbon_node import RibbonNode, id_core_from_label, node_title

_WORKBENCH_ATTR = "_vba_workbench_dlg"

_STATUS_META = {
    "ready": ("Ready", "status_ready", 0),
    "sig_mismatch": ("Sig Mismatch", "status_warn", 3),
    "missing": ("Missing Sub", "status_danger", 4),
    "invalid": ("Invalid Name", "status_danger", 5),
    "unassigned": ("Unassigned", "status_muted", 1),
    "unscanned": ("Unscanned", "status_muted", 2),
}

_FILTER_CHOICES = (
    ("All Controls", "all"),
    ("Assigned Callbacks", "assigned"),
    ("Issues Only (Sig / Missing / Invalid)", "issues"),
    ("Dynamic (onLoad / get*)", "dynamic"),
)


def _node_display_label(node: RibbonNode) -> str:
    if node.node_type == "root":
        return "Ribbon (customUI)"
    return node.label or node.attributes.get("idMso") or node.node_id


def _node_attr_macro(node: RibbonNode, attr_name: str) -> str:
    if attr_name == "onLoad" and node.node_type == "root":
        return (
            node.attributes.get("onLoad")
            or node.preserved_blocks.get("customui_attribs", {}).get("onLoad")
            or ""
        ).strip()
    return (node.attributes.get(attr_name) or "").strip()


class VbaWorkbenchWindow(tk.Toplevel):
    """Detachable native ttk Workbench: Control (Left) -> Event & VBA Sub & COM Actions (Right)."""

    def __init__(self, studio) -> None:
        super().__init__(studio)
        self.withdraw()
        self.studio = studio
        self.title("VBA Callback Workbench (COM)")

        self._snapshot: VbaProjectSnapshot | None = None
        self._snapshot_file: str = ""
        self._all_items: list[CallbackStatusItem] = []
        self._item_by_key: dict[tuple[str, str], CallbackStatusItem] = {}
        self._iid_to_target: dict[str, tuple[RibbonNode, str | None]] = {}
        self._selected_node: RibbonNode | None = None
        self._selected_event: str = ""
        self._event_display_to_attr: dict[str, str] = {}
        self._attr_to_event_display: dict[str, str] = {}
        self._busy = False
        self._suppress_select = False
        self._suppress_macro_trace = False

        self.filter_mode_var = tk.StringVar(value=_FILTER_CHOICES[0][0])
        self.search_var = tk.StringVar(value="")
        self.event_var = tk.StringVar(value="")
        self.macro_var = tk.StringVar(value="")
        self.target_module_var = tk.StringVar(value=DEFAULT_CALLBACK_MODULE)

        self._build_ui()
        self.macro_var.trace_add("write", self._on_macro_text_changed)
        self.bind("<Escape>", lambda _e: self.on_close())
        self.protocol("WM_DELETE_WINDOW", self.on_close)

        # Prefer studio's currently selected node if it supports callbacks
        if studio.selected_node is not None and allowed_events_for_node(studio.selected_node):
            self._selected_node = studio.selected_node
            events = allowed_events_for_node(studio.selected_node)
            self._selected_event = events[0] if events else ""

        self.refresh_from_studio()
        self.minsize(760, 500)
        self.studio._center_dialog(self, width=920, height=590, modal=False)

    # ------------------------------------------------------------------ UI construction
    def _build_ui(self) -> None:
        # 1. Top Header (Document COM status + Global Scan / Sync All / Open in Office)
        hdr = ttk.Frame(self, padding=(10, 8, 10, 6))
        hdr.pack(side="top", fill="x")

        title_col = ttk.Frame(hdr)
        title_col.pack(side="left", fill="x", expand=True)
        ttk.Label(
            title_col,
            text="VBA Callback Workbench (COM)",
            font=FONT_UI_TITLE,
            foreground=C_TEXT,
        ).pack(anchor="w")
        self.lbl_com_status = ttk.Label(
            title_col,
            text="Not scanned",
            font=FONT_UI_SMALL,
            foreground=C_TEXT_MUTED,
        )
        self.lbl_com_status.pack(anchor="w")

        hdr_btns = ttk.Frame(hdr)
        hdr_btns.pack(side="right")
        self.btn_scan = ttk.Button(hdr_btns, text="Scan VBA", width=11, command=self.on_scan_vba)
        self.btn_scan.pack(side="left", padx=(0, 4))
        self.btn_sync_all = ttk.Button(
            hdr_btns, text="Sync All (0)", width=13, command=self.on_sync_all
        )
        self.btn_sync_all.pack(side="left", padx=(0, 4))
        self.btn_open_office = ttk.Button(
            hdr_btns, text="Open in Office", width=13, command=self.studio.on_open_in_office
        )
        self.btn_open_office.pack(side="left")

        ttk.Separator(self, orient="horizontal").pack(side="top", fill="x")

        # 2. Bottom Summary & Close Bar (pack bottom-first)
        foot = ttk.Frame(self, padding=(10, 6))
        foot.pack(side="bottom", fill="x")
        ttk.Separator(self, orient="horizontal").pack(side="bottom", fill="x")

        self.lbl_summary = ttk.Label(
            foot, text="", font=FONT_UI_SMALL, foreground=C_TEXT_SECONDARY
        )
        self.lbl_summary.pack(side="left")
        ttk.Button(foot, text="Close", width=9, command=self.on_close).pack(side="right")

        # 3. Main 2-Pane Split (Left: Controls & Assigned Events | Right: Event -> Sub -> VBA Actions)
        paned = ttk.PanedWindow(self, orient="horizontal")
        paned.pack(side="top", fill="both", expand=True, padx=10, pady=8)

        # ---- Left Pane: Filter + Control/Event Tree ----
        left = ttk.Frame(paned, padding=(0, 0, 6, 0))

        l_filter = ttk.Frame(left)
        l_filter.pack(side="top", fill="x", pady=(0, 6))
        self.cmb_filter = ttk.Combobox(
            l_filter,
            textvariable=self.filter_mode_var,
            values=[label for label, _key in _FILTER_CHOICES],
            state="readonly",
            width=21,
        )
        self.cmb_filter.pack(side="left", padx=(0, 4))
        self.cmb_filter.bind("<<ComboboxSelected>>", lambda _e: self._rebuild_tree())

        self.ent_search = ttk.Entry(l_filter, textvariable=self.search_var, width=14)
        self.ent_search.pack(side="left", fill="x", expand=True, padx=(0, 2))
        self.search_var.trace_add("write", lambda *_a: self._rebuild_tree())
        self.btn_clear_search = ttk.Button(
            l_filter, text="×", width=2, command=lambda: self.search_var.set("")
        )
        self.btn_clear_search.pack(side="left")

        tree_wrap = ttk.Frame(left)
        tree_wrap.pack(side="top", fill="both", expand=True)

        self.tree = ttk.Treeview(
            tree_wrap,
            columns=("info", "status"),
            show="tree headings",
            selectmode="browse",
        )
        self.tree.heading("#0", text="Ribbon Control / Event", anchor="w")
        self.tree.heading("info", text="VBA Sub", anchor="w")
        self.tree.heading("status", text="Status", anchor="w")

        self.tree.column("#0", width=185, minwidth=130, stretch=True)
        self.tree.column("info", width=115, minwidth=80, stretch=True)
        self.tree.column("status", width=88, minwidth=75, stretch=False)

        self.tree.tag_configure("control_row", font=FONT_UI, foreground=C_TEXT)
        self.tree.tag_configure("status_ready", font=FONT_UI, foreground=C_SUCCESS)
        self.tree.tag_configure("status_warn", font=FONT_UI, foreground="#B45309")
        self.tree.tag_configure("status_danger", font=FONT_UI, foreground=C_DANGER)
        self.tree.tag_configure("status_muted", font=FONT_UI, foreground=C_TEXT_MUTED)

        sb_tree = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb_tree.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb_tree.pack(side="right", fill="y")

        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.tree.bind("<Double-Button-1>", lambda _e: self.on_select_in_tree())

        # ---- Right Pane: Clear 1 -> 2 -> 3 Control/Event/Sub Workflow ----
        right = ttk.Frame(paned, padding=(8, 0, 0, 0))

        # Selected Control Header
        ctrl_hdr = ttk.Frame(right)
        ctrl_hdr.pack(fill="x", pady=(0, 6))
        self.lbl_detail_title = ttk.Label(
            ctrl_hdr,
            text="Select a Ribbon control on the left",
            font=FONT_UI_TITLE,
            foreground=C_TEXT,
        )
        self.lbl_detail_title.pack(side="left", fill="x", expand=True)
        self.btn_select_tree = ttk.Button(
            ctrl_hdr, text="Select in Tree", width=12, command=self.on_select_in_tree
        )
        self.btn_select_tree.pack(side="right")

        # Step 1: Choose Event for this Control
        ev_row = ttk.Frame(right)
        ev_row.pack(fill="x", pady=(0, 2))
        ttk.Label(ev_row, text="Event:", width=11, anchor="w").pack(side="left")
        self.cmb_event = ttk.Combobox(
            ev_row,
            textvariable=self.event_var,
            values=(),
            state="readonly",
        )
        self.cmb_event.pack(side="left", fill="x", expand=True)
        self.cmb_event.bind("<<ComboboxSelected>>", self._on_event_selected)

        self.lbl_detail_sig = ttk.Label(
            right,
            text="",
            font=FONT_UI_SMALL,
            foreground=C_TEXT_MUTED,
        )
        self.lbl_detail_sig.pack(anchor="w", pady=(2, 8))

        # Step 2: Assign VBA Sub to selected Event (Ribbon XML)
        ttk.Label(
            right,
            text="1. Assign VBA Sub to Event (Ribbon XML)",
            font=FONT_UI,
            foreground=C_PRIMARY,
        ).pack(anchor="w")
        ttk.Separator(right, orient="horizontal").pack(fill="x", pady=(2, 6))

        link_row = ttk.Frame(right)
        link_row.pack(fill="x", pady=(0, 10))
        ttk.Label(link_row, text="VBA Sub:", width=11, anchor="w").pack(side="left")
        self.cmb_macro = ttk.Combobox(link_row, textvariable=self.macro_var, values=())
        self.cmb_macro.pack(side="left", fill="x", expand=True, padx=(0, 4))
        self.cmb_macro.bind("<Return>", lambda _e: self.on_apply_event_macro())
        self.btn_apply = ttk.Button(
            link_row, text="Apply", width=8, command=self.on_apply_event_macro
        )
        self.btn_apply.pack(side="left", padx=(0, 4))
        self.btn_clear = ttk.Button(
            link_row, text="Clear", width=7, command=self.on_clear_macro
        )
        self.btn_clear.pack(side="left")

        # Step 3: Direct VBA Update / Insert in Office File
        ttk.Label(
            right,
            text="2. Direct VBA Action (Office File on Disk)",
            font=FONT_UI,
            foreground=C_PRIMARY,
        ).pack(anchor="w")
        ttk.Separator(right, orient="horizontal").pack(fill="x", pady=(2, 6))

        mod_row = ttk.Frame(right)
        mod_row.pack(fill="x", pady=(0, 6))
        ttk.Label(mod_row, text="Target Module:", width=13, anchor="w").pack(side="left")
        self.cmb_target_mod = ttk.Combobox(
            mod_row,
            textvariable=self.target_module_var,
            values=(DEFAULT_CALLBACK_MODULE,),
        )
        self.cmb_target_mod.pack(side="left", fill="x", expand=True)

        act_row = ttk.Frame(right)
        act_row.pack(fill="x", pady=(0, 6))
        self.btn_update_sig = ttk.Button(
            act_row,
            text="Update Signature in VBA",
            command=self.on_update_signature,
        )
        self.btn_update_sig.pack(side="left", padx=(0, 4))
        self.btn_insert_sub = ttk.Button(
            act_row,
            text="Insert Sub into VBA",
            command=self.on_insert_sub,
        )
        self.btn_insert_sub.pack(side="left", padx=(0, 4))
        self.btn_copy_code = ttk.Button(
            act_row, text="Copy Code", width=10, command=self.on_copy_code
        )
        self.btn_copy_code.pack(side="right")

        self.lbl_detail_note = ttk.Label(
            right,
            text="",
            font=FONT_UI_SMALL,
            foreground=C_TEXT_SECONDARY,
            wraplength=430,
            justify="left",
        )
        self.lbl_detail_note.pack(anchor="w", fill="x", pady=(0, 6))

        # Preview / Signature Diff Viewer (identical styling to main_window._show_text_viewer)
        txt_wrap = ttk.Frame(right)
        txt_wrap.pack(fill="both", expand=True)

        self.txt_preview = tk.Text(
            txt_wrap,
            wrap="none",
            font=FONT_CODE,
            bg=C_SURFACE_CODE,
            fg=C_TEXT,
            selectbackground=C_SELECT_BG,
            selectforeground=C_TEXT,
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=C_BORDER,
            highlightcolor=C_FOCUS,
            padx=8,
            pady=6,
            state="disabled",
        )
        sb_y = ttk.Scrollbar(txt_wrap, orient="vertical", command=self.txt_preview.yview)
        sb_x = ttk.Scrollbar(txt_wrap, orient="horizontal", command=self.txt_preview.xview)
        self.txt_preview.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        self.txt_preview.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")
        txt_wrap.grid_rowconfigure(0, weight=1)
        txt_wrap.grid_columnconfigure(0, weight=1)

        self.txt_preview.tag_configure(
            "heading", font=(FONT_CODE[0], FONT_CODE[1], "bold"), foreground=C_PRIMARY
        )
        self.txt_preview.tag_configure("diff_old", background="#FEE2E2", foreground=C_DANGER)
        self.txt_preview.tag_configure("diff_new", background="#DCFCE7", foreground=C_SUCCESS)
        self.txt_preview.tag_configure("comment", foreground=C_TEXT_MUTED)

        paned.add(left, weight=46)
        paned.add(right, weight=54)

    # ------------------------------------------------------------------ state helpers
    def _set_btn(self, btn: ttk.Button, enabled: bool) -> None:
        if enabled:
            btn.state(["!disabled"])
        else:
            btn.state(["disabled", "!alternate"])

    def _current_filter_key(self) -> str:
        sel = self.filter_mode_var.get()
        for label, key in _FILTER_CHOICES:
            if label == sel:
                return key
        return "all"

    def _current_target_module(self) -> str:
        return self.target_module_var.get().strip() or DEFAULT_CALLBACK_MODULE

    def _has_macro_file(self) -> bool:
        return bool(
            self.studio.file_path
            and os.path.isfile(self.studio.file_path)
            and self.studio.is_macro_enabled is not False
        )

    def _iter_callback_nodes(self) -> list[RibbonNode]:
        nodes: list[RibbonNode] = []

        def walk(node: RibbonNode) -> None:
            if allowed_events_for_node(node):
                nodes.append(node)
            for child in node.children:
                walk(child)

        walk(self.studio.ribbon_model)
        return nodes

    def _find_node_by_id(self, node_id: str) -> RibbonNode | None:
        def walk(node: RibbonNode) -> RibbonNode | None:
            if node.node_id == node_id:
                return node
            for ch in node.children:
                hit = walk(ch)
                if hit is not None:
                    return hit
            return None

        return walk(self.studio.ribbon_model)

    def _evaluate_single_binding(self, node: RibbonNode, attr_name: str) -> CallbackStatusItem:
        item = self._item_by_key.get((node.node_id, attr_name))
        if item is not None:
            return item
        macro = _node_attr_macro(node, attr_name)
        ctype = "customUI" if node.node_type == "root" else node.node_type
        cat = (
            "action"
            if (node.node_type != "root" and attr_name in ("onAction", "onChange"))
            else "dynamic"
        )
        binding = CallbackBinding(
            node=node,
            attr_name=attr_name,
            macro_name=macro,
            control_label=_node_display_label(node),
            control_type=ctype,
            category=cat,
        )
        return analyze_all_callbacks([binding], self._snapshot)[0]

    def _node_event_items(self, node: RibbonNode) -> list[CallbackStatusItem]:
        """Return evaluated `CallbackStatusItem`s for all currently assigned events on `node`."""
        items: list[CallbackStatusItem] = []
        for attr in allowed_events_for_node(node):
            if _node_attr_macro(node, attr):
                items.append(self._evaluate_single_binding(node, attr))
        return items

    def _default_event_for_node(self, node: RibbonNode) -> str:
        events = allowed_events_for_node(node)
        if not events:
            return ""
        for attr in events:
            if _node_attr_macro(node, attr):
                return attr
        return events[0]

    @property
    def _selected_item(self) -> CallbackStatusItem | None:
        """Return the evaluated `CallbackStatusItem` for the currently selected `(node, event)`."""
        if self._selected_node is None or not self._selected_event:
            return None
        return self._evaluate_single_binding(self._selected_node, self._selected_event)

    # ------------------------------------------------------------------ refresh & tree
    def refresh_from_studio(self) -> None:
        """Re-evaluate Ribbon callbacks against the current snapshot and update widgets."""
        cur_path = (
            os.path.normcase(os.path.abspath(self.studio.file_path)) if self.studio.file_path else ""
        )
        if cur_path != self._snapshot_file:
            self._snapshot = None
            self._snapshot_file = cur_path

        bindings = extract_all_callback_bindings(self.studio.ribbon_model, include_unassigned=True)
        self._all_items = analyze_all_callbacks(bindings, self._snapshot)
        self._item_by_key = {
            (it.binding.node.node_id, it.binding.attr_name): it for it in self._all_items
        }

        if self._selected_node is not None:
            resolved = self._find_node_by_id(self._selected_node.node_id)
            self._selected_node = resolved

        self._refresh_module_and_sub_choices()
        self._refresh_header_and_counts()
        self._rebuild_tree()

    def _refresh_module_and_sub_choices(self) -> None:
        if self._snapshot is not None:
            std_mods = [m.name for m in self._snapshot.modules if m.module_type == 1]
            if DEFAULT_CALLBACK_MODULE not in std_mods:
                std_mods.append(DEFAULT_CALLBACK_MODULE)
            self.cmb_target_mod.configure(values=tuple(std_mods))

            dups = self._snapshot.duplicate_procedure_names
            sub_choices = [
                p.assignment_name(dups)
                for p in self._snapshot.all_procedures
                if p.is_assignable
            ]
            self.cmb_macro.configure(values=tuple(dict.fromkeys(sub_choices)))
        else:
            self.cmb_target_mod.configure(values=(DEFAULT_CALLBACK_MODULE,))
            self.cmb_macro.configure(values=())

    def _pending_sync_operations(self) -> list[VbaSyncOperation]:
        if self._snapshot is None:
            return []
        ops: list[VbaSyncOperation] = []
        seen_inserts: set[str] = set()
        seen_updates: set[tuple[str, str]] = set()
        target_mod = self._current_target_module()

        for item in self._all_items:
            b = item.binding
            if item.status == "sig_mismatch" and item.update_plan and item.update_plan.can_update:
                key = (
                    item.update_plan.module_name.lower(),
                    item.update_plan.procedure_name.lower(),
                )
                if key not in seen_updates:
                    seen_updates.add(key)
                    ops.append(
                        VbaSyncOperation(
                            action="update_signature",
                            module_name=item.update_plan.module_name,
                            procedure_name=item.update_plan.procedure_name,
                            callback_attr=b.attr_name,
                            control_type=b.control_type,
                            control_label=b.control_label,
                        )
                    )
            elif item.status == "missing" and not item.conflict_note:
                macro = b.macro_name.strip()
                if macro and macro.lower() not in seen_inserts:
                    seen_inserts.add(macro.lower())
                    mod_name = macro.rsplit(".", 1)[0] if "." in macro else target_mod
                    ops.append(
                        VbaSyncOperation(
                            action="insert_sub",
                            module_name=mod_name,
                            procedure_name=macro,
                            callback_attr=b.attr_name,
                            control_type=b.control_type,
                            control_label=b.control_label,
                        )
                    )
        return ops

    def _refresh_header_and_counts(self) -> None:
        fname = os.path.basename(self.studio.file_path) if self.studio.file_path else "Untitled"
        if not self.studio.file_path:
            status_txt = "No file opened — design callbacks or open a macro-enabled Office file to scan VBA."
            status_fg = C_TEXT_MUTED
        elif self.studio.is_macro_enabled is False:
            status_txt = f"{fname} — Macro-free format (.xlsx/.docx/.pptx) cannot contain VBA."
            status_fg = C_DANGER
        elif self._snapshot is None:
            status_txt = f"{fname} — Not scanned yet (click Scan VBA to inspect VBProject)."
            status_fg = C_TEXT_MUTED
        else:
            mods = len(self._snapshot.modules)
            subs = sum(1 for p in self._snapshot.all_procedures if p.is_assignable)
            src_note = "active Office instance" if self._snapshot.opened_from_active else "disk COM"
            status_txt = f"{fname} — Scanned via {src_note}: {mods} module(s), {subs} Sub(s)"
            status_fg = C_SUCCESS
        self.lbl_com_status.configure(text=status_txt, foreground=status_fg)

        assigned_items = [it for it in self._all_items if it.binding.macro_name.strip()]
        counts = {k: 0 for k in _STATUS_META}
        for it in assigned_items:
            counts[it.status] = counts.get(it.status, 0) + 1
        self.lbl_summary.configure(
            text=(
                f"{len(assigned_items)} assigned callback(s) · "
                f"{counts['ready']} Ready · "
                f"{counts['sig_mismatch']} Sig Mismatch · "
                f"{counts['missing']} Missing"
            )
        )

        sync_ops = self._pending_sync_operations()
        self.btn_sync_all.configure(text=f"Sync All ({len(sync_ops)})")
        self.btn_scan.configure(text="Rescan VBA" if self._snapshot is not None else "Scan VBA")

        can_com = not self._busy and self._has_macro_file()
        self._set_btn(self.btn_scan, can_com)
        self._set_btn(self.btn_sync_all, can_com and bool(sync_ops))
        self._set_btn(self.btn_open_office, not self._busy and bool(self.studio.file_path))

    def _worst_status_for_items(self, items: list[CallbackStatusItem]) -> str:
        if not items:
            return "unassigned"
        return max(items, key=lambda it: _STATUS_META.get(it.status, ("", "", 0))[2]).status

    def _rebuild_tree(
        self,
        select_node_id: str | None = None,
        select_event: str | None = None,
    ) -> None:
        prev_nid = select_node_id or (self._selected_node.node_id if self._selected_node else None)
        prev_ev = select_event if select_event is not None else self._selected_event
        fkey = self._current_filter_key()
        query = self.search_var.get().strip().lower()

        self._suppress_select = True
        try:
            for iid in self.tree.get_children(""):
                self.tree.delete(iid)
            self._iid_to_target.clear()

            target_iid: str | None = None
            first_iid: str | None = None

            for idx, node in enumerate(self._iter_callback_nodes()):
                ev_items = self._node_event_items(node)

                if fkey == "assigned" and not ev_items:
                    continue
                if fkey == "issues":
                    ev_items = [
                        it for it in ev_items if it.status in ("sig_mismatch", "missing", "invalid")
                    ]
                    if not ev_items:
                        continue
                elif fkey == "dynamic":
                    ev_items = [it for it in ev_items if it.binding.category == "dynamic"]
                    if not ev_items and node.node_type not in ("root", "dynamicMenu"):
                        continue

                if query:
                    node_hay = f"{_node_display_label(node)} {node.node_id} {node.node_type}".lower()
                    matched_children = [
                        it
                        for it in ev_items
                        if query in f"{it.binding.attr_name} {it.binding.macro_name}".lower()
                    ]
                    if query not in node_hay and not matched_children:
                        continue
                    if query not in node_hay:
                        ev_items = matched_children

                ctrl_iid = f"ctrl_{idx}"
                if node.node_type == "root":
                    ctrl_text = "Ribbon (customUI)"
                else:
                    ctrl_text = f"{_node_display_label(node)} ({node.node_type})"

                if len(ev_items) == 1:
                    only = ev_items[0]
                    info_text = f"{only.binding.attr_name}: {only.binding.macro_name}"
                elif ev_items:
                    info_text = f"{len(ev_items)} event(s)"
                else:
                    info_text = "—"

                worst = self._worst_status_for_items(ev_items)
                status_text, status_tag, _prio = _STATUS_META.get(
                    worst, (worst, "status_muted", 0)
                )
                self.tree.insert(
                    "",
                    "end",
                    iid=ctrl_iid,
                    text=ctrl_text,
                    values=(info_text, status_text),
                    tags=(status_tag,),
                    open=bool(ev_items),
                )
                self._iid_to_target[ctrl_iid] = (node, None)
                if first_iid is None:
                    first_iid = ctrl_iid

                if prev_nid == node.node_id and target_iid is None:
                    target_iid = ctrl_iid

                for c_idx, it in enumerate(ev_items):
                    ev_iid = f"{ctrl_iid}_ev_{c_idx}"
                    ev_status, ev_tag, _ = _STATUS_META.get(
                        it.status, (it.status, "status_muted", 0)
                    )
                    self.tree.insert(
                        ctrl_iid,
                        "end",
                        iid=ev_iid,
                        text=it.binding.attr_name,
                        values=(it.binding.macro_name, ev_status),
                        tags=(ev_tag,),
                    )
                    self._iid_to_target[ev_iid] = (node, it.binding.attr_name)
                    if prev_nid == node.node_id and prev_ev == it.binding.attr_name:
                        target_iid = ev_iid

            chosen = target_iid or first_iid
            if chosen is not None:
                self.tree.selection_set(chosen)
                self.tree.focus(chosen)
                self.tree.see(chosen)
                node, ev = self._iid_to_target[chosen]
                self._selected_node = node
                allowed = allowed_events_for_node(node)
                if ev:
                    self._selected_event = ev
                elif prev_nid == node.node_id and prev_ev in allowed:
                    self._selected_event = prev_ev
                else:
                    self._selected_event = self._default_event_for_node(node)
            else:
                self._selected_node = None
                self._selected_event = ""
        finally:
            self._suppress_select = False

        self._refresh_detail()

    def _on_tree_select(self, _event=None) -> None:
        if self._suppress_select:
            return
        sel = self.tree.selection()
        if not sel or sel[0] not in self._iid_to_target:
            self._selected_node = None
            self._selected_event = ""
        else:
            node, ev = self._iid_to_target[sel[0]]
            same_node = self._selected_node is node
            self._selected_node = node
            allowed = allowed_events_for_node(node)
            if ev:
                self._selected_event = ev
            elif same_node and self._selected_event in allowed:
                pass
            else:
                self._selected_event = self._default_event_for_node(node)
        self._refresh_detail()

    def _on_event_selected(self, _event=None) -> None:
        disp = self.event_var.get()
        attr = self._event_display_to_attr.get(disp)
        if not attr or self._selected_node is None:
            return
        self._selected_event = attr
        # Sync child selection in left tree if this event is already listed there
        for iid, (n, ev) in self._iid_to_target.items():
            if n is self._selected_node and ev == attr:
                self._suppress_select = True
                try:
                    self.tree.selection_set(iid)
                    self.tree.focus(iid)
                    self.tree.see(iid)
                finally:
                    self._suppress_select = False
                break
        self._refresh_detail()

    def _on_macro_text_changed(self, *_args) -> None:
        if self._suppress_macro_trace:
            return
        item = self._selected_item
        if item is None:
            return
        typed = self.macro_var.get().strip()
        applied = item.binding.macro_name.strip()
        if typed != applied:
            if typed:
                self.lbl_detail_note.configure(
                    text=f"Pending edit: click 'Apply' to bind '{typed}' to {self._selected_event}.",
                    foreground=C_PRIMARY,
                )
            else:
                self.lbl_detail_note.configure(
                    text=f"Pending edit: click 'Apply' or 'Clear' to remove {self._selected_event}.",
                    foreground=C_PRIMARY,
                )

    def _refresh_detail(self) -> None:
        node = self._selected_node
        if node is None:
            self.lbl_detail_title.configure(text="No Ribbon control selected")
            self.cmb_event.configure(values=())
            self.event_var.set("")
            self.lbl_detail_sig.configure(
                text="Select a control on the left to choose an Event and assign a VBA Sub."
            )
            self._suppress_macro_trace = True
            try:
                self.macro_var.set("")
            finally:
                self._suppress_macro_trace = False
            self.lbl_detail_note.configure(text="", foreground=C_TEXT_SECONDARY)
            self._set_preview_lines(
                [("Select a Ribbon control on the left to configure its callbacks.", "comment")]
            )
            for btn in (
                self.btn_apply,
                self.btn_clear,
                self.btn_update_sig,
                self.btn_insert_sub,
                self.btn_copy_code,
                self.btn_select_tree,
            ):
                self._set_btn(btn, False)
            return

        events = allowed_events_for_node(node)
        if self._selected_event not in events:
            self._selected_event = self._default_event_for_node(node)

        # Populate Event selector with ALL schema-valid events for this control
        self._event_display_to_attr.clear()
        self._attr_to_event_display.clear()
        ev_labels: list[str] = []
        for idx, attr in enumerate(events):
            ev_item = self._evaluate_single_binding(node, attr)
            macro = ev_item.binding.macro_name.strip()
            if macro:
                st_txt = _STATUS_META.get(ev_item.status, (ev_item.status,))[0]
                suffix = f"{macro} [{st_txt}]"
            else:
                suffix = "(not set)"
            role = "Primary" if idx == 0 and attr in ("onAction", "onChange", "onLoad", "getContent") else "Dynamic"
            disp = f"{attr} ({role})  —  {suffix}"
            self._event_display_to_attr[disp] = attr
            self._attr_to_event_display[attr] = disp
            ev_labels.append(disp)

        self.cmb_event.configure(values=tuple(ev_labels))
        if self._selected_event in self._attr_to_event_display:
            self.event_var.set(self._attr_to_event_display[self._selected_event])

        item = self._selected_item
        assert item is not None
        b = item.binding

        if node.node_type == "root":
            self.lbl_detail_title.configure(text="Control: Ribbon (customUI)")
        else:
            self.lbl_detail_title.configure(
                text=f"Control: {_node_display_label(node)}  ({node.node_type} · {node.node_id})"
            )

        exp_params = expected_param_clause(b.control_type, b.attr_name)
        proc_name = b.macro_name.rsplit(".", 1)[-1] if b.macro_name else "MyCallback"
        self.lbl_detail_sig.configure(text=f"Required signature: Sub {proc_name}({exp_params})")

        self._suppress_macro_trace = True
        try:
            self.macro_var.set(b.macro_name)
        finally:
            self._suppress_macro_trace = False

        can_edit = not self._busy
        can_com = can_edit and self._has_macro_file()
        self._set_btn(self.btn_apply, can_edit)
        self._set_btn(self.btn_clear, can_edit and bool(b.macro_name))
        self._set_btn(self.btn_select_tree, True)

        can_update = bool(
            can_com
            and item.status == "sig_mismatch"
            and item.update_plan is not None
            and item.update_plan.can_update
            and not item.update_plan.already_compatible
        )
        can_insert = bool(can_com and item.status == "missing" and not item.conflict_note)
        self._set_btn(self.btn_update_sig, can_update)
        self._set_btn(self.btn_insert_sub, can_insert)

        lines: list[tuple[str, str]] = []
        note = ""
        note_fg = C_TEXT_SECONDARY

        if item.conflict_note:
            note = f"Conflict: {item.conflict_note}"
            note_fg = C_DANGER
        elif item.status == "ready" and item.matched_proc is not None:
            p = item.matched_proc
            note = f"Matched {p.module_name}.{p.name} (lines {p.start_line}–{p.end_line}) — signature OK."
            note_fg = C_SUCCESS
            lines.append(
                (f"' Module: {p.module_name} (lines {p.start_line}-{p.end_line})", "comment")
            )
            for ln in (p.code_snippet or p.signature).splitlines():
                lines.append((ln, ""))
        elif item.status == "sig_mismatch" and item.update_plan is not None:
            plan = item.update_plan
            note = plan.reason
            if plan.has_custom_params_warning:
                note += " Warning: existing custom parameters will be replaced."
            note_fg = "#B45309" if plan.can_update else C_DANGER
            lines.append(
                (f"' Signature Diff — Module: {plan.module_name} (line {plan.start_line})", "heading")
            )
            for ln in plan.old_declaration.splitlines():
                lines.append((f"- {ln}", "diff_old"))
            for ln in plan.new_declaration.splitlines():
                lines.append((f"+ {ln}", "diff_new"))
            if item.matched_proc and item.matched_proc.code_snippet:
                lines.append(("", ""))
                lines.append(("' Current procedure body:", "comment"))
                for ln in item.matched_proc.code_snippet.splitlines():
                    lines.append((ln, ""))
        elif item.status == "missing":
            target_mod = (
                b.macro_name.rsplit(".", 1)[0]
                if "." in b.macro_name
                else self._current_target_module()
            )
            note = f"Sub '{b.macro_name}' not found in VBA. Click 'Insert Sub into VBA' to add to [{target_mod}]."
            note_fg = C_DANGER
            stub = generate_callback_stub_for_binding(b)
            lines.append((f"' Stub preview for module [{target_mod}]:", "heading"))
            for ln in stub.splitlines():
                lines.append((ln, ""))
        elif item.status == "invalid":
            note = f"'{b.macro_name}' is not a valid VBA identifier (use letters, digits, '_', or Module.SubName)."
            note_fg = C_DANGER
            lines.append(("' Fix the VBA Sub name above and click Apply.", "comment"))
        elif item.status == "unassigned":
            note = (
                f"Event '{b.attr_name}' is not assigned on '{b.control_label}'. "
                "Pick an existing VBA Sub or type a new name, then click 'Apply'."
            )
            note_fg = C_TEXT_MUTED
            core = id_core_from_label(b.control_label) or "Action"
            sample_name = (
                "Ribbon_OnLoad"
                if b.attr_name == "onLoad"
                else (f"On{core}" if b.attr_name in ("onAction", "onChange") else f"{b.attr_name[:1].upper()}{b.attr_name[1:]}_{core}")
            )
            sample_binding = CallbackBinding(
                node=b.node,
                attr_name=b.attr_name,
                macro_name=sample_name,
                control_label=b.control_label,
                control_type=b.control_type,
                category=b.category,
            )
            lines.append((f"' Example stub for {b.attr_name}:", "comment"))
            for ln in generate_callback_stub_for_binding(sample_binding).splitlines():
                lines.append((ln, ""))
        else:  # unscanned
            note = "Click 'Scan VBA' to check this Sub against the Office file's VBProject."
            note_fg = C_TEXT_MUTED
            stub = generate_callback_stub_for_binding(b)
            lines.append(("' Generated stub preview:", "comment"))
            for ln in stub.splitlines():
                lines.append((ln, ""))

        self.lbl_detail_note.configure(text=note, foreground=note_fg)
        self._set_preview_lines(lines)
        self._set_btn(self.btn_copy_code, bool(lines))

    def _set_preview_lines(self, tagged_lines: list[tuple[str, str]]) -> None:
        self.txt_preview.configure(state="normal")
        self.txt_preview.delete("1.0", "end")
        for idx, (text, tag) in enumerate(tagged_lines):
            if idx > 0:
                self.txt_preview.insert("end", "\n")
            if tag:
                self.txt_preview.insert("end", text, (tag,))
            else:
                self.txt_preview.insert("end", text)
        self.txt_preview.configure(state="disabled")

    # ------------------------------------------------------------------ 2-Way XML actions
    def on_apply_event_macro(self) -> None:
        node = self._selected_node
        attr = self._selected_event
        if node is None or not attr:
            return
        raw = self.macro_var.get().strip()
        if raw and not RE_MACRO_VALID.match(raw):
            messagebox.showwarning(
                "Invalid Macro Name",
                f"'{raw}' is not a valid VBA macro identifier.\n"
                "Use letters, digits, '_' (optionally Module.SubName).",
                parent=self,
            )
            return
        self.studio.apply_callback_binding(node, attr, raw)
        self._rebuild_tree(select_node_id=node.node_id, select_event=attr)
        self.studio.set_status(
            f"Applied {attr} = '{raw}' on '{_node_display_label(node)}'"
            if raw
            else f"Cleared {attr} on '{_node_display_label(node)}'",
            ok=True,
        )

    # Backward-compatible alias for callers/tests
    on_link_macro = on_apply_event_macro

    def on_clear_macro(self) -> None:
        node = self._selected_node
        attr = self._selected_event
        if node is None or not attr:
            return
        self.studio.apply_callback_binding(node, attr, "")
        self._rebuild_tree(select_node_id=node.node_id, select_event=attr)
        self.studio.set_status(f"Cleared {attr} on '{_node_display_label(node)}'")

    def on_select_in_tree(self) -> None:
        node = self._selected_node
        if node is None:
            return
        self.studio.selected_node = node
        self.studio.tree_pane.refresh(select_node=node)
        self.studio.prop_pane.refresh(node)

    def on_copy_code(self) -> None:
        item = self._selected_item
        if item is None:
            return
        if item.matched_proc and item.status == "ready":
            code = item.matched_proc.code_snippet or item.matched_proc.signature
        elif item.binding.macro_name.strip() and RE_MACRO_VALID.match(item.binding.macro_name.strip()):
            code = generate_callback_stub_for_binding(item.binding)
        else:
            code = self.txt_preview.get("1.0", "end-1c")
        if not code.strip():
            return
        self.clipboard_clear()
        self.clipboard_append(code)
        self.studio.set_status("Copied VBA code to clipboard", ok=True)

    # ------------------------------------------------------------------ COM operations
    def _set_busy(self, busy: bool, message: str | None = None) -> None:
        self._busy = busy
        if message:
            self.lbl_com_status.configure(text=message, foreground=C_PRIMARY)
        self._refresh_header_and_counts()
        self._refresh_detail()

    def _run_com_task(self, busy_msg: str, worker_fn, on_success) -> None:
        if self._busy:
            return
        self._set_busy(True, busy_msg)

        def worker() -> None:
            try:
                res = worker_fn()
            except Exception as exc:
                self.after(0, lambda e=exc: self._finish_com_error(e))
                return
            self.after(0, lambda r=res: self._finish_com_success(r, on_success))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_com_error(self, exc: Exception) -> None:
        if not self.winfo_exists():
            return
        self._set_busy(False)
        self._refresh_header_and_counts()
        messagebox.showerror("COM VBA Error", str(exc), parent=self)

    def _finish_com_success(self, result, on_success) -> None:
        if not self.winfo_exists():
            return
        self._busy = False
        on_success(result)

    def on_scan_vba(self) -> None:
        if not self._has_macro_file():
            messagebox.showinfo(
                "Macro-Enabled File Required",
                "Open a macro-enabled Office file (.xlsm, .docm, .pptm, ...) first.",
                parent=self,
            )
            return
        path = self.studio.file_path
        self._run_com_task(
            f"Scanning VBA modules in {os.path.basename(path)}...",
            lambda: read_vba_project_com(path),
            self._apply_scanned_snapshot,
        )

    def _apply_scanned_snapshot(self, snapshot: VbaProjectSnapshot) -> None:
        self._snapshot = snapshot
        self._snapshot_file = os.path.normcase(os.path.abspath(snapshot.file_path))
        self.refresh_from_studio()
        self.studio.set_status(
            f"Scanned VBA: {len(snapshot.modules)} module(s), {len(snapshot.all_procedures)} procedure(s)",
            ok=True,
        )

    def _prepare_direct_write(self) -> str | None:
        if not self._has_macro_file():
            return None
        path = self.studio.file_path
        try:
            self.studio._ensure_backup_before_write(path)
        except Exception as exc:
            messagebox.showerror("Cannot Write File", str(exc), parent=self)
            return None
        return path

    def on_update_signature(self) -> None:
        item = self._selected_item
        if item is None or item.update_plan is None or not item.update_plan.can_update:
            return
        plan = item.update_plan
        path = self._prepare_direct_write()
        if not path:
            return

        if plan.has_custom_params_warning:
            if not messagebox.askyesno(
                "Overwrite Existing Parameters?",
                f"'{plan.procedure_name}' currently has custom parameters:\n"
                f"{plan.old_declaration}\n\n"
                f"Replace with:\n{plan.new_declaration}?",
                parent=self,
            ):
                return

        self._run_com_task(
            f"Updating {plan.module_name}.{plan.procedure_name} directly in {os.path.basename(path)}...",
            lambda: update_vba_procedure_signature_com(
                path,
                plan.module_name,
                plan.procedure_name,
                control_type=item.binding.control_type,
                callback_attr=item.binding.attr_name,
            ),
            self._on_signature_updated,
        )

    def _on_signature_updated(self, res) -> None:
        self._snapshot = res.snapshot
        self._snapshot_file = os.path.normcase(os.path.abspath(res.snapshot.file_path))
        self.refresh_from_studio()
        msg = (
            f"Updated signature for '{res.module_name}.{res.procedure_name}' directly in file"
            if res.saved_to_disk
            else f"'{res.module_name}.{res.procedure_name}' was already compatible"
        )
        self.studio.set_status(msg, ok=True)

    def on_insert_sub(self) -> None:
        item = self._selected_item
        if item is None or item.status != "missing":
            return
        path = self._prepare_direct_write()
        if not path:
            return

        b = item.binding
        macro = b.macro_name.strip()
        mod_name = macro.rsplit(".", 1)[0] if "." in macro else self._current_target_module()
        stub = generate_callback_stub_for_binding(b)

        self._run_com_task(
            f"Inserting '{macro}' into [{mod_name}]...",
            lambda: insert_vba_stub_com(
                path,
                mod_name,
                macro,
                callback_attr=b.attr_name,
                control_type=b.control_type,
                control_label=b.control_label,
                stub_code=stub,
            ),
            lambda res: self._on_batch_synced(res, single_label=macro),
        )

    def on_sync_all(self) -> None:
        ops = self._pending_sync_operations()
        if not ops:
            return
        path = self._prepare_direct_write()
        if not path:
            return

        upd_cnt = sum(1 for op in ops if op.action == "update_signature")
        ins_cnt = sum(1 for op in ops if op.action == "insert_sub")
        if not messagebox.askyesno(
            "Confirm Direct VBA Sync",
            f"Apply {len(ops)} change(s) directly to '{os.path.basename(path)}'?\n\n"
            f"• Update signature: {upd_cnt}\n"
            f"• Insert missing Sub: {ins_cnt}\n\n"
            "(A .bak backup is created automatically before the first write.)",
            parent=self,
        ):
            return

        self._run_com_task(
            f"Syncing {len(ops)} VBA callback(s) into {os.path.basename(path)}...",
            lambda: sync_vba_callbacks_com(path, ops),
            self._on_batch_synced,
        )

    def _on_batch_synced(self, res, *, single_label: str | None = None) -> None:
        self._snapshot = res.snapshot
        self._snapshot_file = os.path.normcase(os.path.abspath(res.snapshot.file_path))
        self.refresh_from_studio()

        if single_label:
            msg = (
                f"Inserted '{single_label}' into VBA"
                if res.inserted
                else f"Skipped '{single_label}'"
            )
        else:
            parts = []
            if res.updated:
                parts.append(f"{len(res.updated)} updated")
            if res.inserted:
                parts.append(f"{len(res.inserted)} inserted")
            if res.created_modules:
                parts.append(f"created {', '.join(res.created_modules)}")
            if res.skipped:
                parts.append(f"{len(res.skipped)} skipped")
            msg = "VBA Sync complete: " + (", ".join(parts) if parts else "no changes needed")
        self.studio.set_status(msg, ok=True)

    def on_close(self) -> None:
        if getattr(self.studio, _WORKBENCH_ATTR, None) is self:
            setattr(self.studio, _WORKBENCH_ATTR, None)
        self.destroy()


def open_vba_workbench(studio) -> VbaWorkbenchWindow:
    """Open (or raise if already open) the standalone VBA Callback Workbench window."""
    existing = getattr(studio, _WORKBENCH_ATTR, None)
    if existing is not None and existing.winfo_exists():
        existing.refresh_from_studio()
        existing.lift()
        existing.focus_force()
        return existing
    dlg = VbaWorkbenchWindow(studio)
    setattr(studio, _WORKBENCH_ATTR, dlg)
    return dlg


def refresh_vba_workbench(studio) -> None:
    """Refresh an open VBA Callback Workbench window when Ribbon XML or file state changes."""
    existing = getattr(studio, _WORKBENCH_ATTR, None)
    if existing is not None and existing.winfo_exists():
        existing.refresh_from_studio()
