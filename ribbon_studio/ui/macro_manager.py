"""
Unified VBA Callback Workbench (`MacroManagerPane`):
Master-detail workbench managing ALL RibbonX callbacks (`onAction`, `onChange`, `onLoad`,
`getEnabled`, `getVisible`, `getLabel`, `getPressed`, `getImage`, `getSupertip`, `getText`)
with live status filtering, direct COM signature updates, direct COM Sub stub insertion,
and single-session batch Sync All into the studio working copy.
"""

from __future__ import annotations

import os
import tkinter as tk
from tkinter import messagebox, ttk

from ..config import (
    C_ACCENT,
    C_BG_CARD,
    C_BORDER,
    C_CODE_FOCUS_BG,
    C_DANGER,
    C_ERROR_BG,
    C_RADIO_SELECTED_BG,
    C_SUCCESS_BG,
    C_SUCCESS_TEXT,
    C_SURFACE_SUBTLE,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_TEXT_SECONDARY,
    C_WARNING,
    C_WARNING_BG,
    C_WARNING_TEXT,
    FONT_UI_BODY,
    FONT_UI_BODY_BOLD,
    FONT_UI_CAPTION,
    FONT_UI_CAPTION_BOLD,
)
from ..constants import RE_MACRO_VALID
from ..core.vba_com import (
    DEFAULT_CALLBACK_MODULE,
    CallbackStatusItem,
    VbaBatchSyncResult,
    VbaProcedureInfo,
    VbaSyncOperation,
    analyze_all_callbacks,
    sync_vba_callbacks_com,
)
from ..core.vba_generator import (
    extract_all_callback_bindings,
    generate_binding_stub,
)
from ..models.ribbon_node import RibbonNode, safe_xml_id
from .code_panes import build_code_editor_surface
from .dialogs import run_vba_scan_async, show_vba_scan_error
from .icons import UIIconVault
from .widgets import FlatPopupMenu, FlatSelector, create_studio_button

_STATUS_BADGE: dict[str, tuple[str, str, str, str]] = {
    # status -> (short_cell, pill_text, fg, bg)
    "ready": ("✓ OK", "✓ Signature OK", C_SUCCESS_TEXT, C_SUCCESS_BG),
    "sig_mismatch": ("⚠ Sig", "⚠ Signature mismatch", C_WARNING_TEXT, C_WARNING_BG),
    "missing": ("✕ Missing", "✕ Not found in VBA", C_DANGER, C_ERROR_BG),
    "invalid": ("✕ Invalid", "✕ Invalid Sub name", C_DANGER, C_ERROR_BG),
    "unscanned": ("⚡ Unscanned", "⚡ Click Scan VBA", C_ACCENT, C_RADIO_SELECTED_BG),
    "unassigned": ("○ None", "○ Unassigned", C_TEXT_MUTED, C_SURFACE_SUBTLE),
}

_ICON_NODE_TYPES = ("button", "toggleButton", "menu", "splitButton")
_NO_DYNAMIC_NODE_TYPES = ("root", "separator", "menuSeparator", "item")


class MacroManagerPane(tk.Frame):
    """Unified Master-Detail VBA Callback Workbench embedded inside `WorkspaceTabsPane`."""

    def __init__(
        self,
        master,
        studio,
        node: RibbonNode | None = None,
        sync_fn=None,
        on_close=None,
    ) -> None:
        super().__init__(master, bg=C_BG_CARD)
        self.studio = studio
        self._sync_fn = sync_fn or sync_vba_callbacks_com
        self._on_close = on_close

        self._snapshot = None
        self._proc_by_key: dict[str, VbaProcedureInfo] = {}
        self._items: list[CallbackStatusItem] = []
        self._visible_items: list[CallbackStatusItem] = []
        self._iid_to_item: dict[str, CallbackStatusItem] = {}
        self._selected_key: tuple[int, str] | None = None
        self._node: RibbonNode | None = node
        self._filter_mode: str = "all"  # "all" | "issues" | "action" | "dynamic"
        self._writing_vba: bool = False
        self._batch_preview_ops: list[VbaSyncOperation] | None = None
        self._suppress_tree_select: bool = False
        self._add_cb_menu: FlatPopupMenu | None = None

        self._icons = UIIconVault.get_photos(16, master=self)
        self._build_ui()
        self.bind("<Destroy>", self._on_destroy)
        self.refresh(select=node)

    def _on_destroy(self, event=None) -> None:
        if event is not None and event.widget is not self:
            return
        if self._add_cb_menu is not None:
            try:
                self._add_cb_menu.close()
            except tk.TclError:
                pass
            self._add_cb_menu = None

    def is_writing_vba(self) -> bool:
        return self._writing_vba

    def badge_summary(self) -> tuple[str, str]:
        """Return `(badge_text, level)` covering ALL assigned callbacks (`onAction`, `onChange`, `onLoad`, `get*`)."""
        bindings = extract_all_callback_bindings(self.studio.ribbon_model, include_unassigned=False)
        total = len(bindings)
        if total == 0:
            return ("", "idle")
        snap = (
            self.studio._get_cached_vba_snapshot_for_active_file()
            if hasattr(self.studio, "_get_cached_vba_snapshot_for_active_file")
            else getattr(self.studio, "vba_snapshot", None)
        )
        if snap is None:
            return (str(total), "idle")
        evaluated = analyze_all_callbacks(bindings, snap)
        ready = sum(1 for it in evaluated if it.status == "ready")
        text = f"{ready}/{total}"
        if ready < total:
            return (text, "warning")
        return (text, "success")

    # ------------------------------------------------------------------ UI build
    def _build_ui(self) -> None:
        # 1. Top Header Bar
        head = tk.Frame(self, bg=C_SURFACE_SUBTLE, padx=10, pady=7)
        head.pack(side="top", fill="x")
        tk.Frame(self, bg=C_BORDER, height=1).pack(side="top", fill="x")

        head_left = tk.Frame(head, bg=C_SURFACE_SUBTLE)
        head_left.pack(side="left", fill="x", expand=True)
        self.lbl_source = tk.Label(
            head_left, text="", font=FONT_UI_BODY_BOLD, bg=C_SURFACE_SUBTLE, fg=C_TEXT_PRIMARY, anchor="w"
        )
        self.lbl_source.pack(fill="x")
        self.lbl_com_info = tk.Label(
            head_left, text="", font=FONT_UI_CAPTION, bg=C_SURFACE_SUBTLE, fg=C_TEXT_MUTED, anchor="w"
        )
        self.lbl_com_info.pack(fill="x")

        head_right = tk.Frame(head, bg=C_SURFACE_SUBTLE)
        head_right.pack(side="right", padx=(8, 0))
        self.btn_sync_all = create_studio_button(
            head_right, "Sync All", self._on_sync_all_clicked, primary=True
        )
        self.btn_rescan = create_studio_button(
            head_right, "Scan VBA", self._on_rescan, primary=True
        )
        self.btn_rescan.pack(side="right")

        # 2. Filter & Target Module Strip
        strip = tk.Frame(self, bg=C_BG_CARD, padx=10, pady=5)
        strip.pack(side="top", fill="x")
        tk.Frame(self, bg=C_BORDER, height=1).pack(side="top", fill="x")

        filter_bar = tk.Frame(strip, bg=C_BG_CARD)
        filter_bar.pack(side="left")
        self._filter_btns: dict[str, tk.Label] = {}
        for key, title in (("all", "All"), ("issues", "Issues"), ("action", "Action"), ("dynamic", "Dynamic")):
            lbl = tk.Label(
                filter_bar,
                text=title,
                font=FONT_UI_CAPTION_BOLD,
                bg=C_BG_CARD,
                fg=C_TEXT_SECONDARY,
                padx=8,
                pady=3,
                cursor="hand2",
            )
            lbl.pack(side="left", padx=(0, 4))
            lbl.bind("<Button-1>", lambda _e, k=key: self.set_filter(k))
            self._filter_btns[key] = lbl

        mod_box = tk.Frame(strip, bg=C_BG_CARD)
        mod_box.pack(side="right")
        tk.Label(
            mod_box, text="Target Module:", font=FONT_UI_CAPTION_BOLD, bg=C_BG_CARD, fg=C_TEXT_MUTED
        ).pack(side="left", padx=(0, 6))
        self.cbo_target_module = FlatSelector(
            mod_box,
            values=(DEFAULT_CALLBACK_MODULE,),
            editable=True,
            font=FONT_UI_BODY,
        )
        if self.cbo_target_module.entry is not None:
            self.cbo_target_module.entry.configure(width=22)
        self.cbo_target_module.set(DEFAULT_CALLBACK_MODULE)
        self.cbo_target_module.pack(side="left")

        # 3. Master-Detail Workbench Body
        body = tk.Frame(self, bg=C_BG_CARD)
        body.pack(side="top", fill="both", expand=True)

        # Left Master Pane: Callback List + Footer
        left = tk.Frame(body, bg=C_BG_CARD, width=292)
        left.pack(side="left", fill="y")
        left.pack_propagate(False)
        tk.Frame(body, bg=C_BORDER, width=1).pack(side="left", fill="y")

        # Left Footer pinned at bottom
        tk.Frame(left, bg=C_BORDER, height=1).pack(side="bottom", fill="x")
        left_footer = tk.Frame(left, bg=C_SURFACE_SUBTLE, padx=8, pady=5)
        left_footer.pack(side="bottom", fill="x")
        self.btn_add_callback = create_studio_button(
            left_footer,
            "+ Add Callback ▾",
            self._open_add_callback_menu,
            variant="chip",
        )
        self.btn_add_callback.pack(side="left")

        # Callback Treeview
        tree_wrap = tk.Frame(left, bg=C_BG_CARD)
        tree_wrap.pack(side="top", fill="both", expand=True)

        style = ttk.Style(self)
        style.configure(
            "VbaList.Treeview",
            background=C_BG_CARD,
            fieldbackground=C_BG_CARD,
            foreground=C_TEXT_PRIMARY,
            rowheight=26,
            font=FONT_UI_BODY,
            borderwidth=0,
        )
        style.configure(
            "VbaList.Treeview.Heading",
            background=C_SURFACE_SUBTLE,
            foreground=C_TEXT_MUTED,
            font=FONT_UI_CAPTION_BOLD,
            relief="flat",
            borderwidth=0,
            padding=(6, 4),
        )
        style.map(
            "VbaList.Treeview",
            background=[("selected", C_RADIO_SELECTED_BG)],
            foreground=[("selected", C_TEXT_PRIMARY)],
        )

        self.cb_tree = ttk.Treeview(
            tree_wrap,
            columns=("control", "event", "status"),
            show="headings",
            selectmode="browse",
            style="VbaList.Treeview",
        )
        self.cb_tree.heading("control", text="Control", anchor="w")
        self.cb_tree.heading("event", text="Event", anchor="w")
        self.cb_tree.heading("status", text="Status", anchor="w")
        self.cb_tree.column("control", width=118, minwidth=72, stretch=True)
        self.cb_tree.column("event", width=82, minwidth=64, stretch=False)
        self.cb_tree.column("status", width=78, minwidth=64, stretch=False)

        self._tree_scroll = ttk.Scrollbar(
            tree_wrap, orient="vertical", command=self.cb_tree.yview, style="Vertical.TScrollbar"
        )
        self.cb_tree.configure(yscrollcommand=self._on_tree_yscroll)
        self.cb_tree.pack(side="left", fill="both", expand=True)
        self.cb_tree.bind("<<TreeviewSelect>>", self._on_list_select)

        self.cb_tree.tag_configure("ready", foreground=C_SUCCESS_TEXT)
        self.cb_tree.tag_configure("sig_mismatch", foreground=C_WARNING_TEXT)
        self.cb_tree.tag_configure("missing", foreground=C_DANGER)
        self.cb_tree.tag_configure("invalid", foreground=C_DANGER)
        self.cb_tree.tag_configure("unscanned", foreground=C_ACCENT)
        self.cb_tree.tag_configure("unassigned", foreground=C_TEXT_MUTED)

        # Right Detail Pane
        right = tk.Frame(body, bg=C_BG_CARD, padx=12, pady=10)
        right.pack(side="left", fill="both", expand=True)

        # Detail Title + Status Pill (pack right-aligned pill BEFORE expanding title)
        detail_head = tk.Frame(right, bg=C_BG_CARD)
        detail_head.pack(side="top", fill="x", pady=(0, 8))
        self.lbl_status_pill = tk.Label(
            detail_head,
            text="",
            font=FONT_UI_CAPTION_BOLD,
            bg=C_SURFACE_SUBTLE,
            fg=C_TEXT_MUTED,
            padx=8,
            pady=2,
        )
        self.lbl_status_pill.pack(side="right", padx=(8, 0))
        self.lbl_detail_title = tk.Label(
            detail_head, text="Select a callback", font=FONT_UI_BODY_BOLD, bg=C_BG_CARD, fg=C_TEXT_PRIMARY, anchor="w"
        )
        self.lbl_detail_title.pack(side="left", fill="x", expand=True)

        # Sub Assignment Row
        self.link_row = tk.Frame(right, bg=C_BG_CARD)
        self.link_row.pack(side="top", fill="x", pady=(0, 8))
        tk.Label(
            self.link_row, text="VBA Sub:", font=FONT_UI_BODY_BOLD, bg=C_BG_CARD, fg=C_TEXT_SECONDARY
        ).pack(side="left", padx=(0, 6))
        self.btn_clear = create_studio_button(
            self.link_row, "Clear", self._on_clear_binding, variant="danger_subtle"
        )
        self.btn_clear.pack(side="right")
        self.btn_link = create_studio_button(self.link_row, "Link", self._on_link_sub, variant="chip")
        self.btn_link.pack(side="right", padx=(0, 4))
        self.cbo_sub = FlatSelector(self.link_row, values=(), editable=True, font=FONT_UI_BODY)
        self.cbo_sub.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self.cbo_sub.bind("<Return>", lambda _e: (self._on_link_sub(), "break")[1])
        self.cbo_sub.bind("<<ComboboxSelected>>", lambda _e: self._on_sub_picked())

        # Context Action Banner (pack right-aligned buttons BEFORE expanding message label)
        self.action_banner = tk.Frame(
            right,
            bg=C_WARNING_BG,
            highlightbackground=C_WARNING,
            highlightthickness=1,
            padx=10,
            pady=7,
        )
        self.banner_btns = tk.Frame(self.action_banner, bg=C_WARNING_BG)
        self.banner_btns.pack(side="right", padx=(10, 0))
        self.btn_banner_primary = create_studio_button(
            self.banner_btns, "Apply", self._on_banner_primary_clicked, primary=True
        )
        self.btn_banner_secondary = create_studio_button(
            self.banner_btns, "Cancel", self._cancel_batch_preview, variant="chip"
        )
        self.btn_banner_primary.pack(side="right")
        self.lbl_banner = tk.Label(
            self.action_banner,
            text="",
            font=FONT_UI_BODY,
            bg=C_WARNING_BG,
            fg=C_TEXT_PRIMARY,
            anchor="w",
            justify="left",
            wraplength=360,
        )
        self.lbl_banner.pack(side="left", fill="x", expand=True)
        self.action_banner.bind("<Configure>", self._on_banner_configure)

        # Code Header Row
        self.code_head = tk.Frame(right, bg=C_BG_CARD)
        self.code_head.pack(side="top", fill="x", pady=(2, 4))
        self.btn_copy_code = create_studio_button(
            self.code_head,
            "Copy Code",
            self._on_copy_code,
            variant="chip",
            icon=self._icons.get("copy"),
        )
        self.btn_copy_code.pack(side="right", padx=(8, 0))
        self.lbl_code_title = tk.Label(
            self.code_head, text="", font=FONT_UI_CAPTION_BOLD, bg=C_BG_CARD, fg=C_TEXT_MUTED, anchor="w"
        )
        self.lbl_code_title.pack(side="left", fill="x", expand=True)

        # Code / Diff Viewer
        self.code_card = tk.Frame(
            right, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1
        )
        self.code_card.pack(side="top", fill="both", expand=True)
        self.txt_code, self.code_gutter, self.code_highlighter = build_code_editor_surface(
            self.code_card, language="vba", readonly=True, height=12
        )
        for tag, bg in (("sub_focus", C_CODE_FOCUS_BG), ("sig_old", C_ERROR_BG), ("sig_new", C_SUCCESS_BG)):
            self.txt_code.tag_configure(tag, background=bg)

        # Bottom inline feedback line
        self.lbl_feedback = tk.Label(
            right, text="", font=FONT_UI_CAPTION, bg=C_BG_CARD, fg=C_TEXT_MUTED, anchor="w"
        )
        self.lbl_feedback.pack(side="bottom", fill="x", pady=(4, 0))

    # ------------------------------------------------------------------ state & refresh
    def _on_tree_yscroll(self, first: str, last: str) -> None:
        self._tree_scroll.set(first, last)
        try:
            needs = float(first) > 0.0 or float(last) < 1.0
        except (TypeError, ValueError):
            needs = False
        if needs:
            if not self._tree_scroll.winfo_manager():
                self._tree_scroll.pack(side="right", fill="y")
        elif self._tree_scroll.winfo_manager():
            self._tree_scroll.pack_forget()

    def set_filter(self, mode: str) -> None:
        if mode not in ("all", "issues", "action", "dynamic"):
            return
        self._filter_mode = mode
        self._batch_preview_ops = None
        self._populate_callback_list()
        self._render_detail()

    def select_binding(self, node: RibbonNode, attr_name: str) -> None:
        self._selected_key = (id(node), attr_name)
        self._node = node
        self._batch_preview_ops = None
        self._populate_callback_list()
        self._render_detail()

    def refresh(self, select: RibbonNode | None = None, *, select_attr: str | None = None) -> None:
        """Re-read all Ribbon callbacks & live VBA snapshot and refresh the Workbench."""
        if not self.winfo_exists():
            return
        self._snapshot = (
            self.studio._get_cached_vba_snapshot_for_active_file()
            if hasattr(self.studio, "_get_cached_vba_snapshot_for_active_file")
            else getattr(self.studio, "vba_snapshot", None)
        )
        self._proc_by_key.clear()
        if self._snapshot is not None:
            for proc in self._snapshot.all_procedures:
                self._proc_by_key.setdefault(proc.name.lower(), proc)
                self._proc_by_key.setdefault(f"{proc.module_name}.{proc.name}".lower(), proc)

        bindings = extract_all_callback_bindings(self.studio.ribbon_model, include_unassigned=True)
        self._items = analyze_all_callbacks(bindings, self._snapshot)

        if select is not None:
            match = None
            if select_attr:
                match = next(
                    (it for it in self._items if it.binding.node is select and it.binding.attr_name == select_attr),
                    None,
                )
            elif self._selected_key is not None and self._selected_key[0] == id(select):
                match = next(
                    (it for it in self._items if it.binding.binding_key == self._selected_key),
                    None,
                )
            if match is None:
                match = next((it for it in self._items if it.binding.node is select), None)
            if match is not None:
                self._selected_key = match.binding.binding_key
                self._node = match.binding.node

        self._update_header()
        self._update_target_modules()
        self._update_sub_choices()
        self._populate_callback_list()
        self._render_detail()

    def _collect_sync_all_operations(self) -> list[VbaSyncOperation]:
        if self._snapshot is None:
            return []
        target_mod = self._target_module_name()
        ops: list[VbaSyncOperation] = []
        seen_updates: set[tuple[str, str]] = set()
        seen_inserts: set[tuple[str, str]] = set()

        for it in self._items:
            b = it.binding
            if it.status == "sig_mismatch" and it.update_plan is not None and it.update_plan.can_update:
                if not it.update_plan.already_compatible and not it.conflict_note:
                    key = (it.update_plan.module_name.lower(), it.update_plan.procedure_name.lower())
                    if key not in seen_updates:
                        seen_updates.add(key)
                        ops.append(
                            VbaSyncOperation(
                                action="update_signature",
                                module_name=it.update_plan.module_name,
                                procedure_name=it.update_plan.procedure_name,
                                callback_attr=b.attr_name,
                                control_type=b.control_type,
                                control_label=b.control_label,
                            )
                        )
            elif it.status == "missing" and not it.conflict_note:
                macro = b.macro_name.strip()
                if "." in macro:
                    mod_name, proc_name = macro.rsplit(".", 1)
                else:
                    mod_name, proc_name = target_mod, macro
                key = (mod_name.lower(), proc_name.lower())
                if key not in seen_inserts:
                    seen_inserts.add(key)
                    ops.append(
                        VbaSyncOperation(
                            action="insert_sub",
                            module_name=mod_name,
                            procedure_name=proc_name,
                            callback_attr=b.attr_name,
                            control_type=b.control_type,
                            control_label=b.control_label,
                            stub_code=generate_binding_stub(b),
                        )
                    )
        return ops

    def _target_module_name(self) -> str:
        raw = (self.cbo_target_module.get() or "").strip()
        return safe_xml_id(raw, prefix="mod") if raw else DEFAULT_CALLBACK_MODULE

    def _update_header(self) -> None:
        st = self.studio
        wc = getattr(st, "work_copy", None)
        if wc is not None:
            self.lbl_source.config(text=f"File: {os.path.basename(wc.source_path)}")
        else:
            self.lbl_source.config(text="No Office document open")

        scanning = bool(getattr(st, "_vba_scanning", False))
        if self._writing_vba:
            info, fg = "Writing VBA updates into working copy via Office COM...", C_ACCENT
        elif scanning:
            info, fg = "Scanning VBA project via Office COM...", C_ACCENT
        elif getattr(st, "_vba_scan_error", None):
            info, fg = f"VBA scan failed: {st._vba_scan_error}", C_DANGER
        elif self._snapshot is not None:
            std_mods = sum(1 for m in self._snapshot.modules if m.module_type == 1)
            subs = sum(1 for p in self._snapshot.all_procedures if p.is_assignable)
            info = f"{self._snapshot.host_app} COM · {std_mods} Standard Module(s) · {subs} assignable Sub(s)"
            fg = C_SUCCESS_TEXT
        elif wc is not None:
            info = "VBA not scanned yet — click Scan VBA to inspect, update signatures, or insert Subs."
            fg = C_TEXT_MUTED
        else:
            info, fg = "Open an Office document (.xlsm, .docm, .pptm) to manage VBA callbacks.", C_TEXT_MUTED
        self.lbl_com_info.config(text=info, fg=fg)

        busy = scanning or self._writing_vba or wc is None
        if self._snapshot is None and wc is not None:
            self.btn_rescan.config(text="Scan VBA", state="disabled" if busy else "normal")
            self.btn_rescan.set_variant("primary")
        else:
            self.btn_rescan.config(text="Rescan VBA", state="disabled" if busy else "normal")
            self.btn_rescan.set_variant("chip")

        sync_ops = self._collect_sync_all_operations()
        if self._snapshot is not None and sync_ops and not busy:
            self.btn_sync_all.config(text=f"Sync All ({len(sync_ops)})", state="normal")
            self.btn_sync_all.set_variant("primary")
            if not self.btn_sync_all.winfo_manager():
                self.btn_sync_all.pack(side="right", padx=(0, 6))
        else:
            if self.btn_sync_all.winfo_manager():
                self.btn_sync_all.pack_forget()

        self.btn_add_callback.config(state="disabled" if busy else "normal")

    def _update_target_modules(self) -> None:
        mods: list[str] = []
        if self._snapshot is not None:
            mods = [m.name for m in self._snapshot.modules if m.module_type == 1]
        if DEFAULT_CALLBACK_MODULE not in mods:
            mods.append(DEFAULT_CALLBACK_MODULE)
        self.cbo_target_module.configure(values=tuple(mods))
        if not self.cbo_target_module.get().strip():
            self.cbo_target_module.set(mods[0] if mods else DEFAULT_CALLBACK_MODULE)

    def _update_sub_choices(self) -> None:
        if self._snapshot is None:
            self.cbo_sub.configure(values=())
            return
        dups = self._snapshot.duplicate_procedure_names
        procs = sorted(
            (p for p in self._snapshot.all_procedures if p.is_assignable),
            key=lambda p: (not p.is_ribbon_callback, p.module_name.lower(), p.name.lower()),
        )
        self.cbo_sub.configure(values=tuple(p.assignment_name(dups) for p in procs))

    def _update_filter_pills(self) -> None:
        counts = {
            "all": len(self._items),
            "issues": sum(1 for it in self._items if it.status in ("sig_mismatch", "missing", "invalid")),
            "action": sum(1 for it in self._items if it.binding.category == "action"),
            "dynamic": sum(1 for it in self._items if it.binding.category == "dynamic"),
        }
        titles = {"all": "All", "issues": "Issues", "action": "Action", "dynamic": "Dynamic"}
        for key, lbl in self._filter_btns.items():
            active = key == self._filter_mode
            cnt = counts[key]
            lbl.configure(
                text=f"{titles[key]} ({cnt})" if cnt else titles[key],
                bg=C_RADIO_SELECTED_BG if active else C_BG_CARD,
                fg=C_ACCENT if active else C_TEXT_SECONDARY,
            )

    def _populate_callback_list(self) -> None:
        self._update_filter_pills()
        if self._filter_mode == "issues":
            visible = [it for it in self._items if it.status in ("sig_mismatch", "missing", "invalid")]
        elif self._filter_mode == "action":
            visible = [it for it in self._items if it.binding.category == "action"]
        elif self._filter_mode == "dynamic":
            visible = [it for it in self._items if it.binding.category == "dynamic"]
        else:
            visible = list(self._items)

        self._visible_items = visible
        self._iid_to_item.clear()
        self._suppress_tree_select = True
        try:
            self.cb_tree.delete(*self.cb_tree.get_children())
            target_iid = ""
            for idx, item in enumerate(visible):
                b = item.binding
                short_status = _STATUS_BADGE.get(item.status, _STATUS_BADGE["unassigned"])[0]
                iid = f"cb_{idx}"
                self.cb_tree.insert(
                    "",
                    "end",
                    iid=iid,
                    values=(b.control_label, b.attr_name, short_status),
                    tags=(item.status,),
                )
                self._iid_to_item[iid] = item
                if self._selected_key == b.binding_key:
                    target_iid = iid

            if not target_iid and visible:
                target_iid = "cb_0"
                self._selected_key = visible[0].binding.binding_key
                self._node = visible[0].binding.node
            if target_iid:
                self.cb_tree.selection_set(target_iid)
                self.cb_tree.focus(target_iid)
                self.cb_tree.see(target_iid)
            elif not visible:
                self._selected_key = None
                self._node = None
        finally:
            self._suppress_tree_select = False

    def _current_item(self) -> CallbackStatusItem | None:
        if self._selected_key is None:
            return self._visible_items[0] if self._visible_items else None
        for it in self._visible_items:
            if it.binding.binding_key == self._selected_key:
                return it
        return self._visible_items[0] if self._visible_items else None

    def _on_list_select(self, _event=None) -> None:
        if self._suppress_tree_select:
            return
        sel = self.cb_tree.selection()
        if not sel:
            return
        item = self._iid_to_item.get(sel[0])
        if item is None:
            return
        if item.binding.binding_key == self._selected_key and self._batch_preview_ops is None:
            return
        self._selected_key = item.binding.binding_key
        self._node = item.binding.node
        self._batch_preview_ops = None
        self._render_detail()
        if item.binding.node.node_type != "root" and hasattr(self.studio, "select_node_in_tree"):
            if self.studio.selected_node is not item.binding.node:
                self.studio.select_node_in_tree(item.binding.node)

    # ------------------------------------------------------------------ Detail pane
    def _set_code(self, text: str) -> None:
        tw = self.txt_code
        tw.config(state="normal")
        tw.delete("1.0", tk.END)
        tw.insert("1.0", text)
        tw.yview_moveto(0.0)
        tw.config(state="disabled")
        self.code_highlighter.highlight()
        tw.update_idletasks()
        self.code_gutter.redraw()

    def _tag_lines(self, tag: str, first: int, last: int) -> None:
        self.txt_code.tag_add(tag, f"{first}.0", f"{last + 1}.0")
        self.txt_code.tag_lower(tag)

    def _hide_banner(self) -> None:
        if self.action_banner.winfo_manager():
            self.action_banner.pack_forget()

    def _show_link_row(self, visible: bool) -> None:
        if visible:
            if not self.link_row.winfo_manager():
                anchor = self.action_banner if self.action_banner.winfo_manager() else self.code_head
                self.link_row.pack(side="top", fill="x", pady=(0, 8), before=anchor)
        elif self.link_row.winfo_manager():
            self.link_row.pack_forget()

    def _show_banner(
        self,
        text: str,
        *,
        bg: str,
        border: str,
        primary_label: str,
        show_cancel: bool = False,
        primary_enabled: bool = True,
    ) -> None:
        self.action_banner.configure(bg=bg, highlightbackground=border)
        self.lbl_banner.configure(text=text, bg=bg)
        self.banner_btns.configure(bg=bg)
        self.btn_banner_primary.config(
            text=primary_label,
            state="normal" if (primary_enabled and not self._writing_vba) else "disabled",
        )
        self.btn_banner_primary.pack_forget()
        self.btn_banner_secondary.pack_forget()
        self.btn_banner_primary.pack(side="right")
        if show_cancel:
            self.btn_banner_secondary.pack(side="right", padx=(0, 6))
        if not self.action_banner.winfo_manager():
            self.action_banner.pack(side="top", fill="x", pady=(0, 8), before=self.code_head)
        w = self.action_banner.winfo_width()
        if w > 1:
            self.banner_btns.update_idletasks()
            avail = max(140, w - self.banner_btns.winfo_reqwidth() - 36)
            self.lbl_banner.configure(wraplength=avail)

    def _render_detail(self) -> None:
        # Batch Sync All preview takes precedence in the right pane
        if self._batch_preview_ops is not None:
            self._show_link_row(False)
            self._render_batch_preview(self._batch_preview_ops)
            return

        self._show_link_row(True)

        item = self._current_item()
        if item is None:
            self._hide_banner()
            self.lbl_detail_title.config(text="No callbacks in current view")
            self.lbl_status_pill.config(text="", bg=C_BG_CARD)
            self.cbo_sub.set("")
            self.btn_link.config(state="disabled")
            self.btn_clear.config(state="disabled")
            self.lbl_code_title.config(text="Ribbon VBA Callbacks")
            self._set_code(
                "' Add controls to your Ribbon, or click '+ Add Callback ▾' below\n"
                "' to configure onLoad or dynamic getEnabled / getVisible / getLabel callbacks."
            )
            return

        b = item.binding
        self._node = b.node
        _short, pill_text, pill_fg, pill_bg = _STATUS_BADGE.get(item.status, _STATUS_BADGE["unassigned"])
        self.lbl_detail_title.config(text=f"{b.control_label}  ·  {b.attr_name}")
        self.lbl_status_pill.config(text=pill_text, fg=pill_fg, bg=pill_bg)

        self.cbo_sub.set(b.macro_name)
        busy = self._writing_vba or getattr(self.studio, "work_copy", None) is None
        self.btn_link.config(state="disabled" if busy else "normal")
        self.btn_clear.config(state="disabled" if (busy or not b.macro_name) else "normal")

        if item.status == "unassigned":
            self._hide_banner()
            self.lbl_code_title.config(text=f"No VBA Sub linked to {b.control_label} ({b.attr_name})")
            self._set_code(
                f"' Pick an existing Sub above or type a new Sub name (e.g. {self._suggest_macro_name(b.node, b.attr_name)})\n"
                "' then click Link to assign it."
            )
            return

        if item.status == "invalid":
            self._hide_banner()
            self.lbl_code_title.config(text="Invalid VBA Sub name")
            self._set_code(
                f"' '{b.macro_name}' is not a valid VBA identifier.\n"
                "' Use letters, digits, and '_' (optionally ModuleName.SubName)."
            )
            return

        if item.status == "ready" and item.matched_proc is not None:
            self._hide_banner()
            proc = item.matched_proc
            src = self._module_source(proc.module_name)
            if src:
                self._set_code(src)
                self._tag_lines("sub_focus", proc.start_line, proc.end_line)
                self.txt_code.yview(f"{max(1, proc.start_line - 2)}.0")
            else:
                self._set_code(proc.code_snippet or proc.signature)
            self.lbl_code_title.config(
                text=f"{proc.module_name} · {proc.visibility} {proc.signature} · lines {proc.start_line}-{proc.end_line}"
            )
            return

        if item.status == "sig_mismatch" and item.matched_proc is not None and item.update_plan is not None:
            proc = item.matched_proc
            plan = item.update_plan
            if item.conflict_note:
                self._show_banner(
                    f"Callback signature conflict: {item.conflict_note} Use a dedicated Sub name for '{b.attr_name}'.",
                    bg=C_ERROR_BG,
                    border=C_DANGER,
                    primary_label="Update Signature in VBA",
                    primary_enabled=False,
                )
            elif plan.can_update and not plan.already_compatible:
                warn = " (Note: existing custom parameters will be replaced.)" if plan.has_custom_params_warning else ""
                self._show_banner(
                    f"Sub '{proc.name}' in [{proc.module_name}] needs Ribbon signature for {b.attr_name}.{warn}",
                    bg=C_WARNING_BG,
                    border=C_WARNING,
                    primary_label="Update Signature in VBA",
                    primary_enabled=True,
                )
            else:
                self._show_banner(
                    plan.reason,
                    bg=C_ERROR_BG,
                    border=C_DANGER,
                    primary_label="Update Signature in VBA",
                    primary_enabled=False,
                )

            # Render inline Before/After diff right inside the live module source
            src = self._module_source(proc.module_name)
            if src and plan.can_update and not plan.already_compatible:
                lines = src.splitlines()
                first, last = plan.start_line, plan.decl_end_line
                old_lines = [f"- {ln}" for ln in plan.old_declaration.splitlines()]
                new_lines = [f"+ {ln}" for ln in plan.new_declaration.splitlines()]
                merged = lines[: first - 1] + old_lines + new_lines + lines[last:]
                self._set_code("\n".join(merged))
                self._tag_lines("sig_old", first, first + len(old_lines) - 1)
                self._tag_lines("sig_new", first + len(old_lines), first + len(old_lines) + len(new_lines) - 1)
                self.txt_code.yview(f"{max(1, first - 2)}.0")
            else:
                self._set_code(src or proc.code_snippet or proc.signature)
            self.lbl_code_title.config(
                text=f"Diff Preview · [{proc.module_name}] line {plan.start_line} ({b.attr_name})"
            )
            return

        if item.status == "missing":
            target_mod = b.macro_name.rsplit(".", 1)[0] if "." in b.macro_name else self._target_module_name()
            stub = generate_binding_stub(b)
            self._show_banner(
                f"Sub '{b.macro_name}' not found in VBA — click to insert directly into [{target_mod}].",
                bg=C_RADIO_SELECTED_BG,
                border=C_ACCENT,
                primary_label=f"Insert into [{target_mod}]",
                primary_enabled=not bool(item.conflict_note),
            )
            self.lbl_code_title.config(text=f"Generated Stub · Target Module: [{target_mod}]")
            self._set_code(stub)
            return

        # unscanned
        self._hide_banner()
        stub = generate_binding_stub(b)
        self.lbl_code_title.config(text=f"Generated Stub ({b.attr_name}) — click Scan VBA to verify or insert")
        self._set_code(stub)

    def _render_batch_preview(self, ops: list[VbaSyncOperation]) -> None:
        n_upd = sum(1 for o in ops if o.action == "update_signature")
        n_ins = sum(1 for o in ops if o.action == "insert_sub")
        parts: list[str] = []
        if n_upd:
            parts.append(f"update {n_upd} signature(s)")
        if n_ins:
            parts.append(f"insert {n_ins} new Sub(s)")
        summary = " and ".join(parts) if parts else "no pending changes"
        self._show_banner(
            f"Sync Plan: {summary} in one Office COM session (working copy only).",
            bg=C_WARNING_BG,
            border=C_WARNING,
            primary_label=f"Apply All ({len(ops)})",
            show_cancel=True,
            primary_enabled=bool(ops),
        )
        self.lbl_detail_title.config(text="Batch Sync Preview")
        self.lbl_status_pill.config(
            text=f"{len(ops)} operation(s)", fg=C_ACCENT, bg=C_RADIO_SELECTED_BG
        )
        self.lbl_code_title.config(text="Operations to apply into working copy")

        lines = ["' === BATCH VBA SYNC PLAN ===", ""]
        old_line_nums: list[int] = []
        new_line_nums: list[int] = []
        plan_by_key = {
            (
                it.update_plan.module_name.lower(),
                it.update_plan.procedure_name.lower(),
                it.binding.attr_name,
            ): it.update_plan
            for it in self._items
            if it.update_plan is not None
        }
        for op in ops:
            if op.action == "update_signature":
                lines.append(f"' [UPDATE SIGNATURE] [{op.module_name}].{op.procedure_name} ({op.callback_attr})")
                plan = plan_by_key.get(
                    (op.module_name.lower(), op.procedure_name.lower(), op.callback_attr)
                )
                if plan is not None and plan.can_update:
                    for ln in plan.old_declaration.splitlines():
                        lines.append(f"- {ln}")
                        old_line_nums.append(len(lines))
                    for ln in plan.new_declaration.splitlines():
                        lines.append(f"+ {ln}")
                        new_line_nums.append(len(lines))
            else:
                lines.append(f"' [INSERT NEW SUB]   [{op.module_name}].{op.procedure_name} ({op.callback_attr})")
                if op.stub_code:
                    lines.append(op.stub_code)
            lines.append("")
        self._set_code("\n".join(lines).rstrip())
        for ln_no in old_line_nums:
            self._tag_lines("sig_old", ln_no, ln_no)
        for ln_no in new_line_nums:
            self._tag_lines("sig_new", ln_no, ln_no)

    def _on_banner_configure(self, event=None) -> None:
        if event is None:
            return
        btn_w = self.banner_btns.winfo_reqwidth() + 36
        avail = max(140, event.width - btn_w)
        if self.lbl_banner.cget("wraplength") != avail:
            self.lbl_banner.configure(wraplength=avail)

    def _module_source(self, module_name: str) -> str:
        if self._snapshot is None:
            return ""
        key = module_name.lower()
        return next((m.source_code for m in self._snapshot.modules if m.name.lower() == key), "")

    def _set_feedback(self, text: str, fg: str = C_TEXT_MUTED) -> None:
        self.lbl_feedback.config(text=text, fg=fg)

    # ------------------------------------------------------------------ Actions
    def _on_rescan(self) -> None:
        self._batch_preview_ops = None
        if hasattr(self.studio, "on_macro_manager_rescan"):
            self.studio.on_macro_manager_rescan()
        elif hasattr(self.studio, "on_scan_vba"):
            self.studio.on_scan_vba()

    def _on_sub_picked(self) -> None:
        # Picking from the dropdown immediately links the Sub for effortless 1-click flow
        if self.cbo_sub.get().strip():
            self._on_link_sub()

    def _on_link_sub(self) -> None:
        item = self._current_item()
        if item is None or self._writing_vba:
            return
        name = self.cbo_sub.get().strip()
        b = item.binding
        if not name:
            self._on_clear_binding()
            return
        if not RE_MACRO_VALID.match(name):
            self._set_feedback(f"Invalid VBA Sub name: '{name}'.", C_DANGER)
            return
        ok = self._apply_binding(b.node, b.attr_name, name)
        if ok:
            self._selected_key = b.binding_key
            self._set_feedback(f"Linked {b.attr_name}='{name}' on '{b.control_label}'.", C_SUCCESS_TEXT)

    def _on_clear_binding(self) -> None:
        item = self._current_item()
        if item is None or self._writing_vba or not item.binding.macro_name:
            return
        b = item.binding
        if b.attr_name in ("onAction", "onChange") and hasattr(self.studio, "confirm_clear_macro"):
            if not self.studio.confirm_clear_macro(b.node, parent=self):
                return
        elif not messagebox.askyesno(
            "Remove Callback",
            f"Remove {b.attr_name}='{b.macro_name}' from '{b.control_label}'?",
            icon="warning",
            parent=self,
        ):
            return
        if self._apply_binding(b.node, b.attr_name, ""):
            self._set_feedback(f"Cleared {b.attr_name} on '{b.control_label}'.", C_TEXT_MUTED)

    def _apply_binding(self, node: RibbonNode, attr_name: str, macro_name: str) -> bool:
        st = self.studio
        if hasattr(st, "apply_callback_binding"):
            return bool(st.apply_callback_binding(node, attr_name, macro_name))
        if attr_name == "onLoad" and hasattr(st, "apply_onload_callback"):
            return bool(st.apply_onload_callback(macro_name))
        if attr_name in ("onAction", "onChange") and hasattr(st, "assign_macro"):
            return bool(st.assign_macro(node, macro_name))
        if hasattr(st, "apply_node_dynamic_callback"):
            return bool(st.apply_node_dynamic_callback(node, attr_name, macro_name))
        return False

    def _on_copy_code(self) -> None:
        text = self.txt_code.get("1.0", "end-1c").strip()
        if not text:
            return
        try:
            self.clipboard_clear()
            self.clipboard_append(text)
            self.update_idletasks()
            self._set_feedback("Copied VBA code to clipboard.", C_SUCCESS_TEXT)
        except tk.TclError:
            pass

    # ------------------------------------------------------------------ Add Callback menu
    @staticmethod
    def _suggest_macro_name(node: RibbonNode, attr_name: str) -> str:
        if attr_name == "onLoad":
            return "Ribbon_OnLoad"
        base = safe_xml_id(node.label or node.node_id, prefix="Ctrl")
        prefix_map = {
            "onAction": "On",
            "onChange": "OnChange",
            "getEnabled": "GetEnabled",
            "getVisible": "GetVisible",
            "getLabel": "GetLabel",
            "getPressed": "GetPressed",
            "getImage": "GetImage",
            "getSupertip": "GetSupertip",
            "getText": "GetText",
        }
        return f"{prefix_map.get(attr_name, attr_name)}_{base}"

    def _open_add_callback_menu(self) -> None:
        if getattr(self.studio, "work_copy", None) is None or self._writing_vba:
            return
        if self._add_cb_menu is None or not self._add_cb_menu.winfo_exists():
            self._add_cb_menu = FlatPopupMenu(self.winfo_toplevel())
        menu = self._add_cb_menu
        menu.delete(0, "end")

        root = self.studio.ribbon_model
        has_onload = bool(
            (root.attributes.get("onLoad") or root.preserved_blocks.get("customui_attribs", {}).get("onLoad") or "").strip()
        )
        menu.add_command(
            label="Ribbon onLoad (IRibbonUI)",
            image=self._icons.get("macro"),
            state="disabled" if has_onload else "normal",
            command=lambda: self._add_callback_for_node(root, "onLoad"),
        )

        target = self.studio.selected_node or (self._node if self._node and self._node.node_type != "root" else None)
        if target is not None and target.node_type not in _NO_DYNAMIC_NODE_TYPES:
            menu.add_separator()
            attrs: list[str] = ["getEnabled", "getVisible", "getLabel"]
            if target.node_type in ("checkBox", "toggleButton"):
                attrs.append("getPressed")
            if target.node_type == "editBox":
                attrs.append("getText")
            if target.node_type in _ICON_NODE_TYPES:
                attrs.append("getImage")
            if target.node_type not in ("tab", "group"):
                attrs.append("getSupertip")

            target_lbl = target.label or target.attributes.get("idMso") or target.node_id
            for attr in attrs:
                already = bool((target.attributes.get(attr) or "").strip())
                menu.add_command(
                    label=f"{target_lbl} · {attr}",
                    image=self._icons.get("sync"),
                    state="disabled" if already else "normal",
                    command=lambda n=target, a=attr: self._add_callback_for_node(n, a),
                )

        menu.popup_for_widget(self.btn_add_callback, prefer_above=True)

    def _add_callback_for_node(self, node: RibbonNode, attr_name: str) -> None:
        suggested = self._suggest_macro_name(node, attr_name)
        if self._apply_binding(node, attr_name, suggested):
            self._filter_mode = "all"
            self.refresh(select=node, select_attr=attr_name)
            self._set_feedback(
                f"Added {attr_name}='{suggested}' — click Insert to write Sub into VBA.",
                C_SUCCESS_TEXT,
            )

    # ------------------------------------------------------------------ Direct COM Write & Batch Sync
    def _on_sync_all_clicked(self) -> None:
        if self._writing_vba:
            return
        ops = self._collect_sync_all_operations()
        if not ops:
            self._set_feedback("All callbacks are already synchronized with VBA.", C_SUCCESS_TEXT)
            return
        self._batch_preview_ops = ops
        self._render_detail()

    def _cancel_batch_preview(self) -> None:
        self._batch_preview_ops = None
        self._render_detail()

    def _on_banner_primary_clicked(self) -> None:
        if self._writing_vba:
            return
        if self._batch_preview_ops is not None:
            ops = list(self._batch_preview_ops)
            self._batch_preview_ops = None
            self._run_com_sync(ops)
            return

        item = self._current_item()
        if item is None:
            return
        b = item.binding
        if item.status == "sig_mismatch" and item.update_plan is not None and item.update_plan.can_update:
            op = VbaSyncOperation(
                action="update_signature",
                module_name=item.update_plan.module_name,
                procedure_name=item.update_plan.procedure_name,
                callback_attr=b.attr_name,
                control_type=b.control_type,
                control_label=b.control_label,
            )
            self._run_com_sync([op])
        elif item.status == "missing":
            macro = b.macro_name.strip()
            if "." in macro:
                mod_name, proc_name = macro.rsplit(".", 1)
            else:
                mod_name, proc_name = self._target_module_name(), macro
            op = VbaSyncOperation(
                action="insert_sub",
                module_name=mod_name,
                procedure_name=proc_name,
                callback_attr=b.attr_name,
                control_type=b.control_type,
                control_label=b.control_label,
                stub_code=generate_binding_stub(b),
            )
            self._run_com_sync([op])

    def _run_com_sync(self, operations: list[VbaSyncOperation]) -> None:
        if not operations or self._writing_vba:
            return
        work_path = (
            self.studio._active_work_path()
            if hasattr(self.studio, "_active_work_path")
            else (getattr(self.studio, "work_copy", None) and self.studio.work_copy.path)
        )
        if not work_path:
            self._set_feedback("No active working copy available for VBA sync.", C_DANGER)
            return

        self._writing_vba = True
        self._update_header()
        self.btn_banner_primary.config(state="disabled")
        self._set_feedback(f"Applying {len(operations)} VBA operation(s) via Office COM...", C_ACCENT)

        run_vba_scan_async(
            self,
            work_path,
            lambda p: self._sync_fn(p, operations),
            on_success=self._on_sync_succeeded,
            on_error=self._on_sync_failed,
        )

    def _on_sync_succeeded(self, result: VbaBatchSyncResult) -> None:
        self._writing_vba = False
        st = self.studio
        if result.saved_to_disk and hasattr(st, "_on_vba_modified"):
            st._on_vba_modified()
        if hasattr(st, "_on_vba_snapshot_updated"):
            st._on_vba_snapshot_updated(result.snapshot)
        else:
            st.vba_snapshot = result.snapshot
            self.refresh()

        parts: list[str] = []
        if result.updated:
            parts.append(f"updated {len(result.updated)} signature(s)")
        if result.inserted:
            parts.append(f"inserted {len(result.inserted)} Sub(s)")
        if result.created_modules:
            parts.append(f"created module {', '.join(result.created_modules)}")
        summary = ", ".join(parts) if parts else "no changes needed"
        msg = f"VBA sync complete: {summary} (click Save to write to document)."
        self._set_feedback(msg, C_SUCCESS_TEXT)
        if hasattr(st, "set_message"):
            st.set_message(msg, level="success")

    def _on_sync_failed(self, exc: Exception) -> None:
        self._writing_vba = False
        self._update_header()
        self._render_detail()
        self._set_feedback(f"VBA sync failed: {type(exc).__name__}", C_DANGER)
        show_vba_scan_error(self, exc)
