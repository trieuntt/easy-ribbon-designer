"""
Embedded Native Tkinter/ttk VBA Event Pane (`VbaEventPane`).

Replaces the Property Inspector on the right side of `EasyRibbonDesigner` whenever
a virtual Event row (`onAction`, `onChange`, `onLoad`, `get*`) is selected under a
control in `TreePane`:
- Scan VBA modules & procedures directly from the opened Office file via COM
- Assign / clear the event's VBA Sub in Ribbon XML (with Undo/Redo)
- Preview Before/After signature diffs and update declarations directly in-place
- Insert missing callback stubs into a chosen module or batch `Sync All`
"""

from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
from dataclasses import replace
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
    C_WARNING,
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
    allowed_events_for_node,
    analyze_all_callbacks,
    extract_all_callback_bindings,
    generate_callback_stub_for_binding,
    read_vba_project_com,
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

    def __init__(self, master: tk.Misc, designer) -> None:
        super().__init__(master, padding=(4, 6, 6, 6))
        self.designer = designer

        self._snapshot: VbaProjectSnapshot | None = None
        self._snapshot_file: str = ""
        self._all_items: list[CallbackStatusItem] = []
        self._item_by_key: dict[tuple[str, str], CallbackStatusItem] = {}

        self._node: RibbonNode | None = None
        self._attr_name: str = ""
        self._busy = False
        self._suppress_macro_trace = False

        self.macro_var = tk.StringVar(value="")
        self._existing_procs = {}

        self._build_ui()
        self.bind("<Configure>", self._fit_text_labels, add="+")
        self.macro_var.trace_add("write", self._on_macro_text_changed)

    def _fit_text_labels(self, event) -> None:
        if event.widget is self and event.width > 20:
            for label in (self.lbl_context, self.lbl_callback, self.lbl_note):
                label.configure(wraplength=event.width - 12)

    # ------------------------------------------------------------------ UI construction
    def _build_ui(self) -> None:
        # 1. Header matching PropPane header
        hdr = ttk.Frame(self)
        hdr.pack(side="top", fill="x", pady=(0, 5))
        self.lbl_title = ttk.Label(
            hdr, text="VBA Event", font=FONT_UI_TITLE, foreground=C_TEXT
        )
        self.lbl_type = ttk.Label(hdr, text="<event>", font=FONT_UI, foreground=C_PRIMARY)
        self.lbl_type.pack(side="right", anchor="n", padx=(6, 0))
        self.lbl_title.pack(side="left", fill="x", expand=True)
        self.lbl_title.bind("<Configure>", lambda e: self.lbl_title.configure(wraplength=max(1, e.width - 4)))

        ttk.Separator(self, orient="horizontal").pack(side="top", fill="x", pady=(0, 6))

        # Control context
        self.lbl_context = ttk.Label(
            self, text="", font=FONT_UI, foreground=C_TEXT_SECONDARY
        )
        self.lbl_context.pack(side="top", anchor="w")
        link_row = ttk.Frame(self)
        link_row.pack(side="top", fill="x", pady=(0, 8))
        self.lbl_callback = ttk.Label(link_row, text="Current Callback: Unassigned", justify="left",
                                      font=FONT_UI_SMALL, foreground=C_TEXT_SECONDARY)
        self.lbl_callback.pack(side="top", anchor="w", pady=(0, 3))
        ttk.Separator(link_row, orient="horizontal").pack(side="top", fill="x", pady=(3, 6))
        callback_controls = ttk.Frame(link_row)
        self._callback_controls = callback_controls
        callback_controls.pack(side="top", fill="x")
        callback_column = ttk.Frame(callback_controls)
        callback_column.pack(side="left", fill="x", expand=True)
        caption = ttk.Frame(callback_column)
        caption.pack(fill="x", pady=(0, 3))
        ttk.Label(caption, text="Select Callback", foreground=C_TEXT).pack(side="left")
        self.btn_scan = ttk.Button(caption, text="Scan VBA", style="Scan.TButton",
                                   width=-1, cursor="hand2", command=self.on_scan_vba)
        self.btn_scan.pack(side="right")
        self.cmb_macro = ttk.Combobox(callback_column, textvariable=self.macro_var, values=())
        self.cmb_macro.bind("<Return>", lambda _e: self.on_apply_event_macro())
        self.cmb_macro.bind("<FocusOut>", self._on_callback_focus_out)
        self.cmb_macro.pack(fill="x")
        action_row = ttk.Frame(callback_controls)
        action_row.pack(side="right", anchor="s", padx=(4, 0))
        self.btn_apply = ttk.Button(action_row, text="Apply", width=-1, command=self.on_apply_event_macro)
        self.btn_apply.pack(side="left", padx=(0, 4))
        self.btn_unassigned = ttk.Button(
            action_row, text="Unassigned", width=-1, command=self.on_unassign_macro
        )
        self.btn_unassigned.pack(side="left")

        self.lbl_note = ttk.Label(
            link_row,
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
        self.btn_copy_code = ttk.Button(self, text="Copy Code", command=self.on_copy_code)
        self.btn_copy_code.pack(side="top", anchor="e", pady=(5, 0))
        self._refresh_com_header()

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
            self.designer.file_path
            and os.path.isfile(self.designer.file_path)
            and self.designer.is_macro_enabled is not False
        )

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
            os.path.normcase(os.path.abspath(self.designer.file_path)) if self.designer.file_path else ""
        )
        if cur_path != self._snapshot_file:
            self._snapshot = None
            self._snapshot_file = cur_path
        self.recompute_analysis()

    def recompute_analysis(self) -> None:
        """Re-evaluate all XML callbacks against the current COM snapshot."""
        cur_path = (
            os.path.normcase(os.path.abspath(self.designer.file_path)) if self.designer.file_path else ""
        )
        if cur_path != self._snapshot_file:
            self._snapshot = None
            self._snapshot_file = cur_path

        bindings = extract_all_callback_bindings(self.designer.ribbon_model, include_unassigned=True)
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
        self._node = node
        self._attr_name = attr_name
        self.recompute_analysis()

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
        self.cmb_macro.configure(values=tuple(self._existing_procs))

    def _refresh_com_header(self) -> None:
        self.btn_scan.configure(text="Rescan VBA" if self._snapshot is not None else "Scan VBA")

        can_com = not self._busy and self._has_macro_file()
        self._set_btn(self.btn_scan, can_com)

    def _draft_item(self) -> CallbackStatusItem | None:
        current = self._current_item()
        if current is None:
            return None
        draft = replace(current.binding, macro_name=self.macro_var.get().strip())
        name = draft.macro_name.lower()
        # Only bindings with this name can contribute a signature conflict.
        others = [it.binding for it in self._all_items
                  if name and it.binding.macro_name.lower() == name
                  and not (it.binding.node is self._node and it.binding.attr_name == self._attr_name)]
        item = analyze_all_callbacks([*others, draft], self._snapshot)[-1]
        if self._snapshot and name and "." not in name:
            matches = [p for p in self._existing_procs.values()
                       if p.name.lower() == name.lower()]
            if len(matches) > 1:
                item.conflict_note = "Multiple Subs match. Select a qualified Module.Sub."
        return item

    def _select_matching_callback(self) -> None:
        """Select an exact dropdown entry when the name identifies one Sub."""
        name = self.macro_var.get().strip().lower()
        if not name:
            return
        choices = list(self._existing_procs)
        matches = [choice for choice in choices if choice.lower() == name]
        if not matches and "." not in name:
            matches = [choice for choice, proc in self._existing_procs.items()
                       if proc.name.lower() == name]
        if len(matches) == 1:
            self._suppress_macro_trace = True
            try:
                self.cmb_macro.current(choices.index(matches[0]))
            finally:
                self._suppress_macro_trace = False

    def _on_callback_focus_out(self, _event=None) -> None:
        self._select_matching_callback()
        if self._node is not None:
            self._render_event_detail(reset_field=False)

    def _render_event_detail(self, *, reset_field: bool = True) -> None:
        current = self._current_item()
        if current is None:
            return
        if reset_field:
            self._suppress_macro_trace = True
            try:
                self.macro_var.set(current.binding.macro_name)
                self._select_matching_callback()
            finally:
                self._suppress_macro_trace = False
        item = self._draft_item()
        if item is None or self._node is None:
            return
        b = item.binding
        node = self._node

        self.lbl_title.configure(text=f"{node.display_path()} › {b.attr_name}")
        if node.node_type == "root":
            self.lbl_context.configure(text="Control: Ribbon (customUI)")
        else:
            self.lbl_context.configure(
                text=f"Control: {node_display_label(node)}  ({node.node_type} · {node.node_id})"
            )

        self.lbl_callback.configure(text=f"Current Callback: {current.binding.macro_name or 'Unassigned'}")

        can_edit = not self._busy
        can_com = can_edit and self._has_macro_file()
        needs_update = item.status == "sig_mismatch"
        plan = item.update_plan
        self.btn_apply.configure(text="Apply & Update" if needs_update else "Apply")
        self._set_btn(self.btn_apply, can_edit and bool(b.macro_name)
                      and item.status != "invalid" and not item.conflict_note
                      and (not needs_update or bool(can_com and plan and plan.can_update)))
        self._set_btn(self.btn_unassigned, can_edit and bool(current.binding.macro_name))

        lines: list[tuple[str, str]] = []
        if item.conflict_note:
            pass
        elif item.status == "ready" and item.matched_proc is not None:
            p = item.matched_proc
            lines.append(
                (f"' Module: {p.module_name} (lines {p.start_line}-{p.end_line})", "comment")
            )
            for ln in (p.code_snippet or p.signature).splitlines():
                lines.append((ln, ""))
        elif item.status == "sig_mismatch" and item.update_plan is not None:
            plan = item.update_plan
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
                else DEFAULT_CALLBACK_MODULE
            )
            stub = generate_callback_stub_for_binding(b)
            lines.append((f"' Stub preview for module [{target_mod}]:", "heading"))
            for ln in stub.splitlines():
                lines.append((ln, ""))
        elif item.status == "invalid":
            lines.append(("' Fix the VBA Sub name above and click Apply.", "comment"))
        elif item.status == "unassigned":
            target_mod = DEFAULT_CALLBACK_MODULE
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
                else DEFAULT_CALLBACK_MODULE
            )
            stub = generate_callback_stub_for_binding(b)
            lines.append((f"' Stub preview (Target Module: [{target_mod}]):", "heading"))
            for ln in stub.splitlines():
                lines.append((ln, ""))

        same_proc = bool(item.matched_proc and current.matched_proc
                         and item.matched_proc.module_name.lower() == current.matched_proc.module_name.lower()
                         and item.matched_proc.name.lower() == current.matched_proc.name.lower())
        pending = b.macro_name != current.binding.macro_name and not same_proc
        status = {
            "ready": "Signature compatible",
            "sig_mismatch": "Sub found · Signature needs update" if plan and plan.can_update
                            else (plan.reason if plan else "Sub cannot be used as a callback"),
            "missing": "Missing Sub · No matching procedure in scanned VBA",
            "invalid": "Invalid VBA callback name",
            "unassigned": "Unassigned",
            "unscanned": "Not verified · Scan VBA to check",
        }.get(item.status, item.status)
        if item.status == "sig_mismatch" and plan and plan.has_custom_params_warning:
            status += " · Existing parameters will be replaced"
        status_color = {
            "ready": C_SUCCESS,
            "sig_mismatch": C_WARNING if plan and plan.can_update else C_DANGER,
            "missing": C_WARNING,
            "invalid": C_DANGER,
            "unassigned": C_TEXT_MUTED,
            "unscanned": C_TEXT_MUTED,
        }.get(item.status, C_TEXT_SECONDARY)
        if item.conflict_note:
            status_color = C_DANGER
        elif pending and item.status in ("ready", "unassigned", "unscanned"):
            status_color = C_PRIMARY
        self._set_note(("Pending changes · " if pending else "") +
                       (item.conflict_note or status), status_color)
        self._set_preview_lines(lines)
        self._set_btn(self.btn_copy_code, bool(lines))

    def _set_note(self, text: str, foreground=C_TEXT_SECONDARY) -> None:
        self.lbl_note.configure(text=text, foreground=foreground)
        if text:
            if not self.lbl_note.winfo_manager():
                self.lbl_note.pack(side="top", anchor="w", fill="x", pady=(5, 0))
        else:
            self.lbl_note.pack_forget()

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
        if self._node is not None and self._attr_name:
            self._render_event_detail(reset_field=False)

    # ------------------------------------------------------------------ XML & navigation actions
    def on_apply_event_macro(self) -> None:
        if self._node is None or not self._attr_name:
            return
        item = self._draft_item()
        if self._busy or item is None or item.conflict_note:
            return
        if item.status == "sig_mismatch":
            self._apply_existing_sub(item)
            return
        raw = self.macro_var.get().strip()
        if not raw or not RE_MACRO_VALID.match(raw):
            if not raw:
                return
            messagebox.showwarning(
                "Invalid Macro Name",
                f"'{raw}' is not a valid VBA macro identifier.\n"
                "Use letters, digits, '_' (optionally Module.SubName).",
                parent=self.winfo_toplevel(),
            )
            return
        self.designer.apply_callback_binding(
            self._node, self._attr_name, raw, keep_event_selection=True
        )
        self.designer.set_status(
            f"Applied {self._attr_name} = '{raw}'" if raw else f"Cleared {self._attr_name}",
            ok=True,
        )

    def _apply_existing_sub(self, item: CallbackStatusItem) -> None:
        proc = item.matched_proc
        plan = item.update_plan
        if proc is None or plan is None or not plan.can_update or self._busy:
            return
        node, attr = self._node, self._attr_name
        root = self.designer.ribbon_model
        original = node_attr_macro(node, attr)
        macro = item.binding.macro_name

        def bind():
            self.designer.apply_callback_binding(node, attr, macro,
                keep_event_selection=self._node is node and self._attr_name == attr)
            self.designer.set_status(f"Applied {attr} = {macro}", ok=True)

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
            ancestor = node
            while ancestor.parent is not None:
                ancestor = ancestor.parent
            if (self.designer.file_path == path and self.designer.ribbon_model is root
                    and ancestor is root and node_attr_macro(node, attr) == original):
                bind()

        self._run_com_task(
            f"Updating {proc.module_name}.{proc.name}...",
            lambda: update_vba_procedure_signature_com(path, proc.module_name, proc.name,
                control_type=ctype, callback_attr=attr),
            complete,
        )

    def on_unassign_macro(self) -> None:
        if self._node is None or not self._attr_name:
            return
        self.designer.tree_pane.pin_event(self._node, self._attr_name)
        self.designer.apply_callback_binding(
            self._node, self._attr_name, "", keep_event_selection=True
        )
        self.designer.set_status(f"Unassigned {self._attr_name}")

    def on_copy_code(self) -> None:
        item = self._draft_item()
        if item is None:
            return
        if item.matched_proc and item.status == "ready":
            code = item.matched_proc.code_snippet or item.matched_proc.signature
        elif item.matched_proc and item.update_plan and item.update_plan.can_update:
            plan = item.update_plan
            code = item.matched_proc.code_snippet.replace(
                plan.old_declaration, plan.new_declaration, 1
            ) or plan.new_declaration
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
        self.designer.set_status("Copied VBA code to clipboard", ok=True)

    # ------------------------------------------------------------------ COM operations
    def _set_busy(self, busy: bool, message: str | None = None) -> None:
        self._busy = busy
        self._refresh_com_header()
        if self._node is not None and self._attr_name:
            self._render_event_detail(reset_field=False)
        if message:
            self.designer.set_status(message)

    def _run_com_task(self, busy_msg: str, worker_fn, on_success, *, quiet: bool = False) -> None:
        if self._busy:
            return
        self._set_busy(True, busy_msg)
        task_path = self.designer.file_path
        result_queue = queue.SimpleQueue()

        def worker() -> None:
            try:
                result_queue.put((True, worker_fn()))
            except Exception as exc:
                result_queue.put((False, exc))

        def poll_result() -> None:
            if not self.winfo_exists():
                return
            try:
                succeeded, result = result_queue.get_nowait()
            except queue.Empty:
                self.after(100, poll_result)
                return
            if succeeded:
                self._finish_com_success(result, on_success, task_path)
            else:
                self._finish_com_error(result, task_path, quiet)

        threading.Thread(target=worker, daemon=True).start()
        self.after(100, poll_result)

    def _finish_com_error(self, exc: Exception, task_path: str, quiet: bool = False) -> None:
        if not self.winfo_exists():
            return
        self._set_busy(False)
        self._refresh_com_header()
        if self.designer.file_path != task_path:
            return
        if quiet:
            self.designer.set_status(f"Automatic VBA scan failed: {exc}", error=True)
            return
        messagebox.showerror("COM VBA Error", str(exc), parent=self.winfo_toplevel())

    def _finish_com_success(self, result, on_success, task_path: str) -> None:
        if not self.winfo_exists():
            return
        self._busy = False
        if self.designer.file_path != task_path:
            self._refresh_com_header()
            return
        on_success(result)

    def on_scan_vba(self, *, automatic: bool = False) -> None:
        if not self._has_macro_file():
            messagebox.showinfo(
                "Macro-Enabled File Required",
                "Open a macro-enabled Office file (.xlsm, .docm, .pptm, ...) first.",
                parent=self.winfo_toplevel(),
            )
            return
        path = self.designer.file_path
        self._run_com_task(
            f"Scanning VBA modules in {os.path.basename(path)}...",
            lambda: read_vba_project_com(path),
            self._apply_scanned_snapshot,
            quiet=automatic,
        )

    def _apply_scanned_snapshot(self, snapshot: VbaProjectSnapshot) -> None:
        draft = self.macro_var.get()
        self._snapshot = snapshot
        self._snapshot_file = os.path.normcase(os.path.abspath(snapshot.file_path))
        self.recompute_analysis()
        if self._node is not None:
            self._suppress_macro_trace = True
            try:
                self.macro_var.set(draft)
            finally:
                self._suppress_macro_trace = False
            self._select_matching_callback()
            self._render_event_detail(reset_field=False)
        self.designer.refresh_tree_events()
        self.designer.set_status(
            f"Scanned VBA: {len(snapshot.modules)} module(s), {len(snapshot.all_procedures)} procedure(s)",
            ok=True,
        )

    def _prepare_direct_write(self) -> str | None:
        if not self._has_macro_file():
            return None
        path = self.designer.file_path
        try:
            self.designer._ensure_backup_before_write(path)
        except Exception as exc:
            messagebox.showerror("Cannot Write File", str(exc), parent=self.winfo_toplevel())
            return None
        return path

    def _on_signature_updated(self, res) -> None:
        self._snapshot = res.snapshot
        self._snapshot_file = os.path.normcase(os.path.abspath(res.snapshot.file_path))
        self.recompute_analysis()
        self.designer.refresh_tree_events()
        msg = (
            f"Updated signature for '{res.module_name}.{res.procedure_name}' directly in file"
            if res.saved_to_disk
            else f"'{res.module_name}.{res.procedure_name}' was already compatible"
        )
        self.designer.set_status(msg, ok=True)
