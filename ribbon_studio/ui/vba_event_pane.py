"""
Embedded Native Tkinter/ttk VBA Event Pane (`VbaEventPane`).

Replaces the Property Inspector on the right side of `RibbonDesignerStudio` whenever
a virtual Event row (`onAction`, `onChange`, `onLoad`, `get*`) is selected under a
control in `TreePane`:
- Scan VBA modules & procedures directly from the opened Office file via COM
- Assign / clear the event's VBA Sub in Ribbon XML (with Undo/Redo)
- Preview Before/After signature diffs and update declarations directly in-place
- Insert missing callback stubs into a chosen module or batch `Sync All`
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
    plan_vba_signature_update,
    read_vba_project_com,
    sync_vba_callbacks_com,
    update_vba_procedure_signature_com,
)
from ..models.ribbon_node import RibbonNode, id_core_from_label

_STATUS_BADGE = {
    "ready": ("Ready", "event_ready"),
    "sig_mismatch": ("Sig Mismatch", "event_warn"),
    "missing": ("Missing Sub", "event_danger"),
    "invalid": ("Invalid", "event_danger"),
    "unassigned": ("Unassigned", "event_muted"),
    "unscanned": ("Unscanned", "event_muted"),
}


def node_display_label(node: RibbonNode) -> str:
    if node.node_type == "root":
        return "Ribbon (customUI)"
    return node.label or node.attributes.get("idMso") or node.node_id


def node_attr_macro(node: RibbonNode, attr_name: str) -> str:
    if attr_name == "onLoad" and node.node_type == "root":
        return (
            node.attributes.get("onLoad")
            or node.preserved_blocks.get("customui_attribs", {}).get("onLoad")
            or ""
        ).strip()
    return (node.attributes.get(attr_name) or "").strip()


def list_node_events(
    node: RibbonNode, pinned_attrs: list[str] | tuple[str, ...] = ()
) -> list[tuple[str, str]]:
    """
    Return ordered `(attr_name, macro_name)` pairs for `node`:
    every assigned valid event plus any explicitly inserted (pinned) unassigned event.
    """
    allowed = allowed_events_for_node(node)
    if not allowed:
        return []
    pinned_set = set(pinned_attrs)
    events: list[tuple[str, str]] = []
    for attr in allowed:
        macro = node_attr_macro(node, attr)
        if macro or attr in pinned_set:
            events.append((attr, macro))
    return events


def _evaluate_binding(
    node: RibbonNode,
    attr_name: str,
    snapshot: VbaProjectSnapshot | None,
    all_items_by_key: dict[tuple[str, str], CallbackStatusItem] | None = None,
) -> CallbackStatusItem:
    if all_items_by_key is not None:
        hit = all_items_by_key.get((node.node_id, attr_name))
        if hit is not None:
            return hit
    macro = node_attr_macro(node, attr_name)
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
        control_label=node_display_label(node),
        control_type=ctype,
        category=cat,
    )
    return analyze_all_callbacks([binding], snapshot)[0]


def event_tree_display(
    node: RibbonNode,
    attr_name: str,
    macro_name: str,
    snapshot: VbaProjectSnapshot | None = None,
    all_items_by_key: dict[tuple[str, str], CallbackStatusItem] | None = None,
) -> str:
    """Format single-column virtual event row label for `TreePane`."""
    if not macro_name:
        return f"Event: {attr_name}  (unassigned)"
    if snapshot is None:
        return f"Event: {attr_name} ▸ {macro_name}"
    item = _evaluate_binding(node, attr_name, snapshot, all_items_by_key)
    badge = _STATUS_BADGE.get(item.status, (item.status, "event_muted"))[0]
    return f"Event: {attr_name} ▸ {macro_name} [{badge}]"


def event_tree_tag(
    node: RibbonNode,
    attr_name: str,
    macro_name: str,
    snapshot: VbaProjectSnapshot | None = None,
    all_items_by_key: dict[tuple[str, str], CallbackStatusItem] | None = None,
) -> str:
    """Return Treeview tag name for semantic coloring of virtual event rows."""
    if not macro_name:
        return "event_muted"
    if not RE_MACRO_VALID.match(macro_name):
        return "event_danger"
    if snapshot is None:
        return "event_link"
    item = _evaluate_binding(node, attr_name, snapshot, all_items_by_key)
    return _STATUS_BADGE.get(item.status, ("", "event_muted"))[1]


class VbaEventPane(ttk.Frame):
    """Right-hand native ttk VBA Event Editor shown when an Event row is selected in TreePane."""

    def __init__(self, master: tk.Misc, studio) -> None:
        super().__init__(master, padding=(4, 6, 6, 6))
        self.studio = studio

        self._snapshot: VbaProjectSnapshot | None = None
        self._snapshot_file: str = ""
        self._all_items: list[CallbackStatusItem] = []
        self._item_by_key: dict[tuple[str, str], CallbackStatusItem] = {}

        self._node: RibbonNode | None = None
        self._attr_name: str = ""
        self._busy = False
        self._suppress_macro_trace = False

        self.macro_var = tk.StringVar(value="")
        self.mode_var = tk.StringVar(value="manual")
        self.existing_var = tk.StringVar(value="")
        self._existing_procs = {}
        self.target_module_var = tk.StringVar(value=DEFAULT_CALLBACK_MODULE)

        self._build_ui()
        self.bind("<Configure>", self._fit_text_labels, add="+")
        self.macro_var.trace_add("write", self._on_macro_text_changed)
        self.target_module_var.trace_add("write", self._on_target_module_changed)

    def _fit_text_labels(self, event) -> None:
        if event.widget is self and event.width > 20:
            for label in (self.lbl_context, self.lbl_sig, self.lbl_note):
                label.configure(wraplength=event.width - 12)

    # ------------------------------------------------------------------ UI construction
    def _build_ui(self) -> None:
        # 1. Header matching PropPane header
        hdr = ttk.Frame(self)
        hdr.pack(side="top", fill="x", pady=(0, 5))
        self.lbl_title = ttk.Label(
            hdr, text="VBA Event", font=FONT_UI_TITLE, foreground=C_TEXT
        )
        self.lbl_title.pack(side="left", fill="x", expand=True)
        self.btn_back_props = ttk.Button(hdr, text="Properties", command=self._on_back_to_properties)
        self.btn_back_props.pack(side="right")

        ttk.Separator(self, orient="horizontal").pack(side="top", fill="x", pady=(0, 6))

        # 2. Global COM Scan & Sync All strip
        com_box = ttk.Frame(self)
        self._com_box = com_box
        com_box.pack(side="top", fill="x", pady=(0, 6))

        com_btns = ttk.Frame(com_box)
        com_btns.pack(side="top", fill="x")
        self.btn_sync_all = ttk.Button(
            com_btns, text="Sync All (0)", width=13, command=self.on_sync_all
        )
        self.btn_sync_all.pack(side="left", padx=(0, 4))

        self.lbl_com_status = ttk.Label(
            com_box,
            text="Not scanned",
            font=FONT_UI_SMALL,
            foreground=C_TEXT_MUTED,
        )
        self.lbl_com_status.pack(anchor="w", pady=(3, 0))

        # 3. Context + Required Signature
        self.lbl_context = ttk.Label(
            self, text="", font=FONT_UI, foreground=C_TEXT
        )
        self.lbl_context.pack(side="top", anchor="w")
        self.lbl_sig = ttk.Label(
            self, text="", font=FONT_UI_SMALL, foreground=C_TEXT_MUTED
        )
        mode_row = ttk.Frame(self)
        self._mode_row = mode_row
        mode_row.pack(fill="x")
        ttk.Radiobutton(mode_row, text="Enter name", variable=self.mode_var,
                        value="manual", command=self._change_mode).pack(side="left")
        ttk.Radiobutton(mode_row, text="Existing Sub", variable=self.mode_var,
                        value="existing", command=self._change_mode).pack(side="left")
        # Keep the actions in the same row in both modes.
        self.btn_scan = ttk.Button(mode_row, text="Scan VBA", width=-1, command=self.on_scan_vba)
        self.btn_scan.pack(side="left", padx=(4, 2))
        self.btn_open_office = ttk.Button(mode_row, text="Open in Office", width=-1,
                                          command=self.studio.on_open_in_office)
        self.btn_open_office.pack(side="left")
        com_box.pack_forget()
        link_row = ttk.Frame(self)
        self._link_row = link_row
        link_row.pack(side="top", fill="x", pady=(0, 8))
        self.lbl_callback = ttk.Label(link_row, text="Callback:")
        self.lbl_callback.pack(side="top", anchor="w", pady=(0, 3))
        self.cmb_macro = ttk.Combobox(link_row, textvariable=self.macro_var, values=())
        self.cmb_macro.pack(side="top", fill="x")
        self.cmb_macro.bind("<Return>", lambda _e: self.on_apply_event_macro())
        self.cmb_existing = ttk.Combobox(link_row, textvariable=self.existing_var, state="readonly")
        self.cmb_existing.bind("<<ComboboxSelected>>", lambda _e: self._render_existing_preview())
        action_row = ttk.Frame(self)
        action_row.pack(side="top", fill="x", pady=(0, 8))
        self.btn_apply = ttk.Button(action_row, text="Apply", width=-1, command=self.on_apply_event_macro)
        self.btn_apply.pack(side="left", padx=(0, 4))
        self.btn_clear = ttk.Button(
            action_row, text="Clear", width=-1, command=self.on_clear_macro
        )
        self.btn_clear.pack(side="left")
        self.btn_remove_event = ttk.Button(action_row, text="Remove Event", command=self.on_remove_event)
        self.btn_remove_event.pack(side="right")

        # 5. Step 2: Direct VBA Action (Office File on Disk)
        ttk.Label(
            self,
            text="Signature",
            font=FONT_UI,
            foreground=C_PRIMARY,
        ).pack(side="top", anchor="w")
        ttk.Separator(self, orient="horizontal").pack(side="top", fill="x", pady=(2, 5))

        mod_row = ttk.Frame(self)
        mod_row.pack(side="top", fill="x", pady=(0, 5))
        ttk.Label(mod_row, text="Insert into Module:", width=17, anchor="w").pack(side="left")
        self.cmb_target_mod = ttk.Combobox(
            mod_row,
            textvariable=self.target_module_var,
            values=(DEFAULT_CALLBACK_MODULE,),
        )
        self.cmb_target_mod.pack(side="left", fill="x", expand=True)

        act_row = ttk.Frame(self)
        act_row.pack(side="top", fill="x", pady=(0, 6))
        self.btn_update_sig = ttk.Button(
            act_row, text="Update Signature", command=self.on_update_signature
        )
        self.btn_update_sig.pack(side="left", padx=(0, 4))
        self.btn_insert_sub = ttk.Button(
            act_row, text="Insert Sub", command=self.on_insert_sub
        )
        self.btn_insert_sub.pack(side="left", padx=(0, 4))
        self.btn_copy_code = ttk.Button(
            act_row, text="Copy Code", command=self.on_copy_code
        )
        self.btn_copy_code.pack(side="left")
        # Existing procedures already have a module. Creation and batch sync
        # are outside the event assignment workflow.
        mod_row.pack_forget()
        self.btn_insert_sub.pack_forget()
        self.btn_update_sig.pack_forget()
        self.btn_sync_all.pack_forget()

        self.lbl_sig.pack(side="top", anchor="w", pady=(0, 4))
        self.lbl_note = ttk.Label(
            self,
            text="",
            font=FONT_UI_SMALL,
            foreground=C_TEXT_SECONDARY,
            wraplength=420,
            justify="left",
        )
        # 6. Read-only Code / Diff Preview
        txt_wrap = ttk.Frame(self)
        self._preview_wrap = txt_wrap
        txt_wrap.pack(side="top", fill="both", expand=True)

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
        self._change_mode()

    # ------------------------------------------------------------------ state & snapshot
    @property
    def snapshot(self) -> VbaProjectSnapshot | None:
        return self._snapshot

    @property
    def items_by_key(self) -> dict[tuple[str, str], CallbackStatusItem]:
        return self._item_by_key

    @staticmethod
    def _set_btn(btn: ttk.Button, enabled: bool) -> None:
        if enabled:
            btn.state(["!disabled"])
        else:
            btn.state(["disabled", "!alternate"])

    def _has_macro_file(self) -> bool:
        return bool(
            self.studio.file_path
            and os.path.isfile(self.studio.file_path)
            and self.studio.is_macro_enabled is not False
        )

    def _current_target_module(self) -> str:
        return self.target_module_var.get().strip() or DEFAULT_CALLBACK_MODULE

    def _current_item(self) -> CallbackStatusItem | None:
        if self._node is None or not self._attr_name:
            return None
        return _evaluate_binding(
            self._node, self._attr_name, self._snapshot, self._item_by_key
        )

    def reset_for_file(self) -> None:
        """Clear cached COM snapshot when document changes or closes."""
        self.clear_selection()
        cur_path = (
            os.path.normcase(os.path.abspath(self.studio.file_path)) if self.studio.file_path else ""
        )
        if cur_path != self._snapshot_file:
            self._snapshot = None
            self._snapshot_file = cur_path
        self.recompute_analysis()

    def recompute_analysis(self) -> None:
        """Re-evaluate all XML callbacks against the current COM snapshot."""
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
        self._refresh_module_and_sub_choices()
        self._refresh_com_header()
        if self._node is not None and self._attr_name:
            self._render_event_detail()

    def show_event(self, node: RibbonNode, attr_name: str) -> None:
        """Display the VBA Event Editor for `(node, attr_name)`."""
        if self._node is not node or self._attr_name != attr_name:
            self.existing_var.set("")
            self.mode_var.set("manual")
        self._node = node
        self._attr_name = attr_name
        self.recompute_analysis()
        self._change_mode()

    def clear_selection(self) -> None:
        """Discard the editor context when the control properties are shown."""
        self._node = None
        self._attr_name = ""

    def _refresh_module_and_sub_choices(self) -> None:
        self._existing_procs = {
            f"{p.module_name}.{p.name}": p
            for p in (self._snapshot.all_procedures if self._snapshot else ())
            if p.is_assignable
        }
        self.cmb_existing.configure(values=tuple(self._existing_procs))
        if self.existing_var.get() not in self._existing_procs:
            self.existing_var.set("")
        if self._snapshot is not None:
            std_mods = [m.name for m in self._snapshot.modules if m.module_type == 1]
            if DEFAULT_CALLBACK_MODULE not in std_mods:
                std_mods.append(DEFAULT_CALLBACK_MODULE)
            self.cmb_target_mod.configure(values=tuple(std_mods))

            self.cmb_macro.configure(values=())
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

    def _refresh_com_header(self) -> None:
        fname = os.path.basename(self.studio.file_path) if self.studio.file_path else "Untitled"
        if not self.studio.file_path:
            txt = "Open a macro-enabled Office file (.xlsm/.docm/.pptm) to scan VBA."
            fg = C_TEXT_MUTED
        elif self.studio.is_macro_enabled is False:
            txt = f"{fname} — Macro-free format cannot contain VBA."
            fg = C_DANGER
        elif self._snapshot is None:
            txt = f"{fname} — Not scanned yet (click Scan VBA)."
            fg = C_TEXT_MUTED
        else:
            mods = len(self._snapshot.modules)
            subs = sum(1 for p in self._snapshot.all_procedures if p.is_assignable)
            assigned = [it for it in self._all_items if it.binding.macro_name.strip()]
            issues = sum(
                1 for it in assigned if it.status in ("sig_mismatch", "missing", "invalid")
            )
            txt = f"{fname} — {mods} module(s), {subs} Sub(s) · {issues} issue(s)"
            fg = C_SUCCESS if issues == 0 else "#B45309"
        self.lbl_com_status.configure(text=txt, foreground=fg)
        self._scan_caption = (
            f"{len(self._snapshot.modules)} modules · "
            f"{sum(1 for p in self._snapshot.all_procedures if p.is_assignable)} Subs"
            if self._snapshot else "Not scanned"
        )
        self._update_callback_caption()

        sync_ops = self._pending_sync_operations()
        self.btn_sync_all.configure(text=f"Sync All ({len(sync_ops)})")
        self.btn_scan.configure(text="Rescan VBA" if self._snapshot is not None else "Scan VBA")

        can_com = not self._busy and self._has_macro_file()
        existing = self.mode_var.get() == "existing"
        self._set_btn(self.btn_scan, existing and can_com)
        self._set_btn(self.btn_sync_all, existing and can_com and bool(sync_ops))
        self._set_btn(self.btn_open_office, existing and not self._busy and bool(self.studio.file_path))

    def _update_callback_caption(self) -> None:
        if self.mode_var.get() == "existing":
            self.lbl_callback.configure(text=f"Callback · {getattr(self, '_scan_caption', 'Not scanned')}")
        else:
            self.lbl_callback.configure(text="Callback:")

    def _render_event_detail(self) -> None:
        item = self._current_item()
        if item is None or self._node is None:
            return
        b = item.binding
        node = self._node

        self.lbl_title.configure(text=f"Event: {b.attr_name}")
        if node.node_type == "root":
            self.lbl_context.configure(text="Control: Ribbon (customUI)")
        else:
            self.lbl_context.configure(
                text=f"Control: {node_display_label(node)}  ({node.node_type} · {node.node_id})"
            )

        exp_params = expected_param_clause(b.control_type, b.attr_name)
        proc_name = b.macro_name.rsplit(".", 1)[-1] if b.macro_name else "MyCallback"
        self.lbl_sig.configure(text=f"Required signature: Sub {proc_name}({exp_params})")

        self._suppress_macro_trace = True
        try:
            self.macro_var.set(b.macro_name)
        finally:
            self._suppress_macro_trace = False

        can_edit = not self._busy
        can_com = can_edit and self._has_macro_file()
        self._set_btn(self.btn_apply, can_edit)
        self._set_btn(self.btn_clear, can_edit and bool(b.macro_name))
        self._set_btn(self.btn_remove_event, can_edit)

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
            note = f"Sub '{b.macro_name}' not found in VBA. Click 'Insert Sub' to add to [{target_mod}]."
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
            target_mod = self._current_target_module()
            note = (
                f"Event '{b.attr_name}' is unassigned. Pick a Sub or type a new name, then click 'Apply'."
            )
            note_fg = C_TEXT_MUTED
            core = id_core_from_label(b.control_label) or "Action"
            sample_name = (
                "Ribbon_OnLoad"
                if b.attr_name == "onLoad"
                else (
                    f"On{core}"
                    if b.attr_name in ("onAction", "onChange")
                    else f"{b.attr_name[:1].upper()}{b.attr_name[1:]}_{core}"
                )
            )
            sample_binding = CallbackBinding(
                node=b.node,
                attr_name=b.attr_name,
                macro_name=sample_name,
                control_label=b.control_label,
                control_type=b.control_type,
                category=b.category,
            )
            lines.append((f"' Example stub (Target Module: [{target_mod}]):", "comment"))
            for ln in generate_callback_stub_for_binding(sample_binding).splitlines():
                lines.append((ln, ""))
        else:  # unscanned
            target_mod = (
                b.macro_name.rsplit(".", 1)[0]
                if "." in b.macro_name
                else self._current_target_module()
            )
            note = "Click 'Scan VBA' to inspect VBProject in the Office file."
            note_fg = C_TEXT_MUTED
            stub = generate_callback_stub_for_binding(b)
            lines.append((f"' Stub preview (Target Module: [{target_mod}]):", "heading"))
            for ln in stub.splitlines():
                lines.append((ln, ""))

        self._set_note(note if item.conflict_note or item.status == "invalid" else "", note_fg)
        self._set_preview_lines(lines)
        self._set_btn(self.btn_copy_code, bool(lines))
        if self.mode_var.get() == "existing":
            self._render_existing_preview()

    def _change_mode(self) -> None:
        existing = self.mode_var.get() == "existing"
        self._com_box.pack_forget()
        self._refresh_com_header()
        self._set_note("")
        self.cmb_macro.pack_forget()
        self.cmb_existing.pack_forget()
        if existing:
            self.cmb_existing.pack(side="top", fill="x")
        else:
            self.cmb_macro.pack(side="top", fill="x")
        self.btn_apply.configure(text="Apply & Update" if existing else "Apply")
        if self._node is not None:
            self._render_event_detail()

    def _set_note(self, text: str, foreground=C_TEXT_SECONDARY) -> None:
        self.lbl_note.configure(text=text, foreground=foreground)
        if text:
            if not self.lbl_note.winfo_manager():
                self.lbl_note.pack(side="top", anchor="w", fill="x", pady=(0, 6),
                                   before=self._preview_wrap)
        else:
            self.lbl_note.pack_forget()

    def _existing_plan(self):
        proc = self._existing_procs.get(self.existing_var.get())
        if proc is None or self._node is None:
            return None
        source = next((m.source_code for m in self._snapshot.modules
                       if m.name.lower() == proc.module_name.lower()), "")
        ctype = "customUI" if self._node.node_type == "root" else self._node.node_type
        return plan_vba_signature_update(proc, control_type=ctype, source_code=source,
                                         callback_attr=self._attr_name)

    def _render_existing_preview(self) -> None:
        plan = self._existing_plan()
        self._set_btn(self.btn_apply, bool(plan and plan.can_update and not self._busy))
        if plan is None:
            self.lbl_sig.configure(text="")
            self._set_note("Scan VBA and select an existing Module.Sub.")
            self._set_preview_lines([])
            return
        self.lbl_sig.configure(text="Signature already compatible" if plan.already_compatible
                               else "Review the signature change before applying.")
        self._set_note(plan.reason if not plan.can_update or plan.has_custom_params_warning else "")
        self._set_preview_lines(
            [(f"- {line}", "diff_old") for line in plan.old_declaration.splitlines()] +
            [(f"+ {line}", "diff_new") for line in plan.new_declaration.splitlines()]
        )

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

    def _on_macro_text_changed(self, *_args) -> None:
        if self._suppress_macro_trace:
            return
        item = self._current_item()
        if item is None:
            return
        typed = self.macro_var.get().strip()
        if self.mode_var.get() == "manual":
            ctype = item.binding.control_type
            name = typed.rsplit(".", 1)[-1] or "MyCallback"
            self.lbl_sig.configure(text=f"Required: Sub {name}({expected_param_clause(ctype, self._attr_name)})")
        applied = item.binding.macro_name.strip()
        if typed != applied:
            if typed:
                self._set_note("Press Apply to save this callback.", C_PRIMARY)
            else:
                self._set_note("Press Clear to remove this callback.", C_PRIMARY)
        else:
            self._set_note("")

    def _on_target_module_changed(self, *_args) -> None:
        # Refresh preview & Sync All immediately when user edits Target Module
        if self._node is not None and self._attr_name:
            self._render_event_detail()
            self._refresh_com_header()

    # ------------------------------------------------------------------ XML & navigation actions
    def _on_back_to_properties(self) -> None:
        if self._node is not None:
            self.studio.select_control_node(self._node)

    def on_apply_event_macro(self) -> None:
        if self._node is None or not self._attr_name:
            return
        if self.mode_var.get() == "existing":
            self._apply_existing_sub()
            return
        raw = self.macro_var.get().strip()
        if raw and not RE_MACRO_VALID.match(raw):
            messagebox.showwarning(
                "Invalid Macro Name",
                f"'{raw}' is not a valid VBA macro identifier.\n"
                "Use letters, digits, '_' (optionally Module.SubName).",
                parent=self.winfo_toplevel(),
            )
            return
        self.studio.apply_callback_binding(
            self._node, self._attr_name, raw, keep_event_selection=True
        )
        self.studio.set_status(
            f"Applied {self._attr_name} = '{raw}'" if raw else f"Cleared {self._attr_name}",
            ok=True,
        )

    def _apply_existing_sub(self) -> None:
        proc = self._existing_procs.get(self.existing_var.get())
        plan = self._existing_plan()
        if proc is None or plan is None or not plan.can_update or self._busy:
            return
        node, attr = self._node, self._attr_name
        macro = proc.assignment_name(self._snapshot.duplicate_procedure_names)

        def bind():
            self.studio.apply_callback_binding(node, attr, macro,
                keep_event_selection=self._node is node and self._attr_name == attr)
            self.studio.set_status(f"Applied {attr} = {macro}", ok=True)

        if plan.already_compatible:
            bind()
            return
        path = self._prepare_direct_write()
        if not path:
            return
        if plan.has_custom_params_warning and not messagebox.askyesno(
            "Update signature", f"Replace parameters in {proc.module_name}.{proc.name}?\n"
            f"{plan.old_declaration}\n{plan.new_declaration}", parent=self.winfo_toplevel()
        ):
            return
        ctype = "customUI" if node.node_type == "root" else node.node_type

        def complete(result):
            self._on_signature_updated(result)
            if self.studio.file_path == path and self._node is node:
                bind()

        self._run_com_task(
            f"Updating {proc.module_name}.{proc.name}...",
            lambda: update_vba_procedure_signature_com(path, proc.module_name, proc.name,
                control_type=ctype, callback_attr=attr),
            complete,
        )

    def on_clear_macro(self) -> None:
        if self._node is None or not self._attr_name:
            return
        self.studio.apply_callback_binding(
            self._node, self._attr_name, "", keep_event_selection=True
        )
        self.studio.set_status(f"Cleared {self._attr_name}")

    def on_remove_event(self) -> None:
        if self._node is None or not self._attr_name:
            return
        self.studio.tree_pane.remove_event_row(self._node, self._attr_name)

    def on_copy_code(self) -> None:
        item = self._current_item()
        if item is None:
            return
        if item.matched_proc and item.status == "ready":
            code = item.matched_proc.code_snippet or item.matched_proc.signature
        elif item.binding.macro_name.strip() and RE_MACRO_VALID.match(
            item.binding.macro_name.strip()
        ):
            code = generate_callback_stub_for_binding(item.binding)
        else:
            code = self.txt_preview.get("1.0", "end-1c")
        if not code.strip():
            return
        top = self.winfo_toplevel()
        top.clipboard_clear()
        top.clipboard_append(code)
        self.studio.set_status("Copied VBA code to clipboard", ok=True)

    # ------------------------------------------------------------------ COM operations
    def _set_busy(self, busy: bool, message: str | None = None) -> None:
        self._busy = busy
        self._refresh_com_header()
        if self._node is not None and self._attr_name:
            self._render_event_detail()
        if message:
            self.lbl_com_status.configure(text=message, foreground=C_PRIMARY)
            self.studio.set_status(message)

    def _run_com_task(self, busy_msg: str, worker_fn, on_success) -> None:
        if self._busy:
            return
        self._set_busy(True, busy_msg)
        task_path = self.studio.file_path

        def worker() -> None:
            try:
                res = worker_fn()
            except Exception as exc:
                self.after(0, lambda e=exc: self._finish_com_error(e))
                return
            self.after(0, lambda r=res: self._finish_com_success(r, on_success, task_path))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_com_error(self, exc: Exception) -> None:
        if not self.winfo_exists():
            return
        self._set_busy(False)
        self._refresh_com_header()
        messagebox.showerror("COM VBA Error", str(exc), parent=self.winfo_toplevel())

    def _finish_com_success(self, result, on_success, task_path: str) -> None:
        if not self.winfo_exists():
            return
        self._busy = False
        if self.studio.file_path != task_path:
            self._refresh_com_header()
            return
        on_success(result)

    def on_scan_vba(self) -> None:
        if not self._has_macro_file():
            messagebox.showinfo(
                "Macro-Enabled File Required",
                "Open a macro-enabled Office file (.xlsm, .docm, .pptm, ...) first.",
                parent=self.winfo_toplevel(),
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
        self.recompute_analysis()
        self.studio.refresh_tree_events()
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
            messagebox.showerror("Cannot Write File", str(exc), parent=self.winfo_toplevel())
            return None
        return path

    def on_update_signature(self) -> None:
        item = self._current_item()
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
                parent=self.winfo_toplevel(),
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
        self.recompute_analysis()
        self.studio.refresh_tree_events()
        msg = (
            f"Updated signature for '{res.module_name}.{res.procedure_name}' directly in file"
            if res.saved_to_disk
            else f"'{res.module_name}.{res.procedure_name}' was already compatible"
        )
        self.studio.set_status(msg, ok=True)

    def on_insert_sub(self) -> None:
        item = self._current_item()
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
            parent=self.winfo_toplevel(),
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
        self.recompute_analysis()
        self.studio.refresh_tree_events()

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
