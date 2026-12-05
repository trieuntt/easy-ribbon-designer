"""
Macro Manager: one non-modal window that links Ribbon controls to VBA Subs.

Block 1: [Control ID] > [Sub · file VBA] > [Assign]; below it the control's ID, label and
current macro (state coloured) with [Clear Macro].
Block 2 shows the VBA module holding that Sub, read from the studio working copy
(read-only, the Sub highlighted), a generated stub when the Sub is not in the file,
and the Before/After preview of a signature update before it is written.
"""

import os
import tkinter as tk
from tkinter import messagebox

from ..config import (
    C_ACCENT,
    C_BG_CARD,
    C_BG_WINDOW,
    C_BORDER,
    C_CODE_FOCUS_BG,
    C_DANGER,
    C_ERROR_BG,
    C_SUCCESS,
    C_SUCCESS_BG,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_WARNING,
    C_WARNING_BG,
    C_SUCCESS_TEXT,
    FONT_CODE_SM_BOLD,
    FONT_UI_BODY,
    FONT_UI_BODY_BOLD,
    FONT_UI_CAPTION_BOLD,
    FONT_UI_TITLE,
)
from ..constants import RE_MACRO_VALID
from ..core.vba_com import (
    VbaProcedureInfo,
    VbaSignatureUpdatePlan,
    VbaSignatureUpdateResult,
    analyze_callback_links,
    plan_vba_signature_update,
    update_vba_procedure_signature_com,
)
from ..core.vba_generator import extract_ribbon_callbacks, generate_callback_stub, signature_group
from ..models.ribbon_node import RibbonNode
from .code_panes import build_code_editor_surface
from .dialogs import run_vba_scan_async, show_vba_scan_error
from .icons import UIIconVault
from .widgets import FlatSelector, create_studio_button

# Control types that call a VBA macro (onAction; onChange for editBox). Not menu / splitButton:
# RibbonX gives them no onAction - their inner buttons carry the macros.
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


def _iter_macro_controls(node: RibbonNode):
    for child in node.children:
        if child.node_type in MACRO_CONTROL_TYPES:
            yield child
        yield from _iter_macro_controls(child)


class MacroManagerPane(tk.Frame):
    """
    Embeddable Macro Manager workspace pane bound to a `RibbonDesignerStudio`.
    Links Ribbon controls to VBA Subs, previews module code & signature diffs,
    and performs 1-click COM signature updates on the hidden working copy.
    """

    def __init__(
        self,
        master,
        studio,
        *,
        node: RibbonNode | None = None,
        update_sig_fn=None,
        on_close=None,
    ):
        super().__init__(master, bg=C_BG_CARD)
        self.studio = studio
        self._update_sig_fn = update_sig_fn or update_vba_procedure_signature_com
        self._on_close = on_close
        self._controls: list[RibbonNode] = []
        self._node: RibbonNode | None = None
        self._last_node_macro: str = ""
        self._snapshot = None
        self._proc_by_key: dict[str, VbaProcedureInfo] = {}
        # (proc, assign_name, node) while the signature Before/After preview is shown
        self._pending: tuple[VbaProcedureInfo, str, RibbonNode] | None = None
        # True while COM writes the working copy; closing then would drop the result.
        self._writing_vba = False

        self._build_ui()
        self.refresh(select=node)

    def is_writing_vba(self) -> bool:
        return self._writing_vba

    def badge_summary(self) -> tuple[str, str]:
        """Return `(badge_text, level)` summarizing callback links for the workspace tab."""
        callbacks = extract_ribbon_callbacks(self.studio.ribbon_model)
        total = len(callbacks)
        if total == 0:
            return ("", "idle")
        snap = self._snapshot or (
            self.studio._get_cached_vba_snapshot_for_active_file()
            if hasattr(self.studio, "_get_cached_vba_snapshot_for_active_file")
            else getattr(self.studio, "vba_snapshot", None)
        )
        if snap is None:
            return (str(total), "idle")
        report = analyze_callback_links(callbacks, snap)
        text = f"{report.ready}/{report.total}"
        if report.missing or report.incompatible:
            return (text, "warning")
        return (text, "success")

    # ------------------------------------------------------------------ layout
    def _build_ui(self) -> None:
        card = tk.Frame(self, bg=C_BG_CARD, padx=12, pady=10)
        card.pack(fill="both", expand=True)

        # Footer first so only the code block shrinks when the pane gets small.
        footer = tk.Frame(card, bg=C_BG_CARD)
        footer.pack(side="bottom", fill="x", pady=(8, 0))
        if self._on_close is not None:
            self.btn_close = create_studio_button(footer, "Close", self._request_close)
            self.btn_close.pack(side="right")
        else:
            self.btn_close = None
        self.lbl_status = tk.Label(
            footer, text="", font=("Segoe UI", 9), bg=C_BG_CARD, fg=C_TEXT_MUTED, anchor="w",
            justify="left",
        )
        self.lbl_status.pack(side="left", fill="x", expand=True)
        self.lbl_status.bind(
            "<Configure>", lambda e: self.lbl_status.config(wraplength=max(200, e.width - 4))
        )

        # Header: document + VBA scan state + Scan VBA
        header = tk.Frame(card, bg=C_BG_CARD)
        header.pack(side="top", fill="x", pady=(0, 8))
        info = tk.Frame(header, bg=C_BG_CARD)
        info.pack(side="left", fill="x", expand=True)
        self.lbl_source = tk.Label(
            info, text="", font=("Segoe UI", 10, "bold"), bg=C_BG_CARD, fg=C_TEXT_PRIMARY, anchor="w"
        )
        self.lbl_source.pack(anchor="w", fill="x")
        self.lbl_vba = tk.Label(
            info, text="", font=("Segoe UI", 9), bg=C_BG_CARD, fg=C_TEXT_MUTED, anchor="w"
        )
        self.lbl_vba.pack(anchor="w", fill="x")
        self.btn_scan = create_studio_button(
            header,
            "Scan VBA",
            self._on_rescan,
            primary=True,
        )
        self.btn_scan.pack(side="right", padx=(8, 0))

        # Block 1
        #   row 1: [Control ID ▾] [Sub · file VBA ▾] [Assign]
        #   row 2: ID · Label · Macro: <state> <name>          [Clear Macro]
        assign = tk.Frame(
            card, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1, padx=12, pady=10
        )
        assign.pack(side="top", fill="x", pady=(0, 8))
        assign.columnconfigure(0, weight=1, uniform="pair")
        assign.columnconfigure(1, weight=1, uniform="pair")
        assign.columnconfigure(2, weight=0)

        for col, text in ((0, "CONTROL ID"), (1, "SUB  ·  FILE VBA")):
            tk.Label(
                assign, text=text, font=("Segoe UI", 8, "bold"), bg=C_BG_CARD, fg=C_TEXT_MUTED
            ).grid(row=0, column=col, sticky="w", pady=(0, 3), padx=(0 if col == 0 else 8, 0))

        self.cbo_control = _combobox(assign, state="readonly")
        self.cbo_control.grid(row=1, column=0, sticky="ew", ipady=2)
        self.cbo_control.bind("<<ComboboxSelected>>", self._on_control_selected)
        self._dropdown = self.cbo_control.ensure_dropdown()
        _bind_type_ahead(self.cbo_control)

        # Pure dropdown: only Subs read from the file VBA can be picked (type a letter to jump).
        self.cbo_sub = _combobox(assign, state="readonly")
        self.cbo_sub.grid(row=1, column=1, sticky="ew", ipady=2, padx=(8, 0))
        _bind_type_ahead(self.cbo_sub)
        self.cbo_sub.bind("<Return>", lambda _e: (self._on_assign(), "break")[1])
        self.cbo_sub.bind("<<ComboboxSelected>>", lambda _e: self._show_code())

        self.btn_assign = create_studio_button(
            assign, "Assign", self._on_assign
        )
        self.btn_assign.grid(row=1, column=2, sticky="ew", padx=(8, 0))

        # Row 2: information about the selected control + its current macro
        info = tk.Frame(assign, bg=C_BG_CARD)
        info.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        info_font = ("Segoe UI", 9)
        key_font = ("Segoe UI", 9, "bold")

        def _pair(caption: str) -> tk.Label:
            tk.Label(info, text=caption, font=key_font, bg=C_BG_CARD, fg=C_TEXT_MUTED).pack(
                side="left"
            )
            value = tk.Label(info, text="", font=info_font, bg=C_BG_CARD, fg=C_TEXT_PRIMARY)
            value.pack(side="left", padx=(3, 14))
            return value

        self.lbl_ctrl_id = _pair("ID:")
        self.lbl_ctrl_label = _pair("Label:")
        tk.Label(info, text="Macro:", font=key_font, bg=C_BG_CARD, fg=C_TEXT_MUTED).pack(
            side="left"
        )
        self.lbl_macro_state = tk.Label(
            info, text="", font=("Segoe UI", 9, "bold"), bg=C_BG_CARD, fg=C_TEXT_MUTED,
            compound="left", padx=0,
        )
        self.lbl_macro_state.pack(side="left", padx=(3, 6))
        self.lbl_macro_name = tk.Label(
            info, text="", font=("Consolas", 9, "bold"), bg=C_BG_CARD, fg=C_TEXT_MUTED, anchor="w"
        )
        self.lbl_macro_name.pack(side="left", fill="x", expand=True)

        self.btn_clear = create_studio_button(
            assign, "Clear Macro", self._on_clear
        )
        self.btn_clear.grid(row=2, column=2, sticky="ew", padx=(8, 0), pady=(8, 0))

        # Keep Scan VBA the same rendered width as Assign and Clear Macro.
        target_w = max(b.winfo_reqwidth() for b in (self.btn_scan, self.btn_assign, self.btn_clear))
        overhead = 2 * (
            int(str(self.btn_scan.cget("padx")))
            + int(str(self.btn_scan.cget("highlightthickness")))
            + int(str(self.btn_scan.cget("bd")))
        )
        self.btn_scan.configure(width=max(0, target_w - overhead))
        assign.columnconfigure(2, minsize=target_w)

        # Block 2: VBA code (read-only) + signature preview bar
        code_head = tk.Frame(card, bg=C_BG_CARD)
        code_head.pack(side="top", fill="x", pady=(0, 4))
        self.lbl_code_title = tk.Label(
            code_head, text="", font=("Segoe UI", 9, "bold"), bg=C_BG_CARD, fg=C_TEXT_PRIMARY,
            anchor="w",
        )
        self.lbl_code_title.pack(side="left", fill="x", expand=True)
        self.btn_copy_code = create_studio_button(
            code_head,
            "Copy Code",
            self._on_copy_code,
            variant="chip",
            icon=getattr(self.studio, "ui_icons", {}).get("copy"),
            tooltip="Copy displayed VBA code / stub to clipboard",
        )
        self.btn_copy_code.pack(side="right", padx=(8, 0))
        # Signature check of the Sub shown in the code block (same font as the macro state)
        self.lbl_badge = tk.Label(
            code_head, text="", font=("Segoe UI", 9, "bold"), bg=C_BG_CARD, fg=C_TEXT_MUTED,
            anchor="e", compound="left", padx=0,
        )
        self.lbl_badge.pack(side="right", padx=(8, 0))

        self.preview_bar = tk.Frame(
            card, bg=C_WARNING_BG, highlightbackground=C_WARNING, highlightthickness=1, padx=8, pady=6
        )
        self.btn_preview_cancel = create_studio_button(
            self.preview_bar, "Cancel", self._on_preview_cancel
        )
        self.btn_preview_cancel.pack(side="right", padx=(6, 0))
        self.btn_preview_apply = create_studio_button(
            self.preview_bar, "Update & Assign", self._on_preview_apply, primary=True,
        )
        self.btn_preview_apply.pack(side="right")
        self.lbl_preview = tk.Label(
            self.preview_bar, text="", font=FONT_UI_BODY, bg=C_WARNING_BG, fg=C_TEXT_PRIMARY,
            anchor="w", justify="left", wraplength=560,
        )
        self.lbl_preview.pack(side="left", fill="x", expand=True)

        self.code_card = tk.Frame(
            card, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1
        )
        self.code_card.pack(side="top", fill="both", expand=True)
        self.txt_code, self.code_gutter, self.code_highlighter = build_code_editor_surface(
            self.code_card, language="vba", readonly=True, height=14
        )
        # The picked Sub uses the same band as the XML Editor's tree-selected node.
        for tag, bg in (("sub_focus", C_CODE_FOCUS_BG), ("sig_old", C_ERROR_BG), ("sig_new", C_SUCCESS_BG)):
            self.txt_code.tag_configure(tag, background=bg)

    # ------------------------------------------------------------------ state from the studio
    def refresh(self, select: RibbonNode | None = None) -> None:
        """Re-read the design and the VBA snapshot from the studio."""
        if not self.winfo_exists():
            return
        self._snapshot = self.studio._get_cached_vba_snapshot_for_active_file()
        self._proc_by_key.clear()
        if self._snapshot is not None:
            for proc in self._snapshot.all_procedures:
                self._proc_by_key.setdefault(proc.name.lower(), proc)
                self._proc_by_key.setdefault(f"{proc.module_name}.{proc.name}".lower(), proc)
        self._update_header()
        self._rebuild_controls(select or self._node)
        if self._pending is not None and self._pending[2] not in self._controls:
            self._hide_preview()  # the previewed control left the design
        if self._pending is None:
            self._refresh_sub_values()
            self._show_code()

    def select_control(self, node: RibbonNode | None) -> None:
        """Select `node` in the Control dropdown and focus the VBA Sub selector."""
        self.refresh(select=node)
        self.cbo_sub.focus_set()

    def _update_header(self) -> None:
        studio = self.studio
        wc = getattr(studio, "work_copy", None)
        if wc is not None:
            self.lbl_source.config(text=f"File: {os.path.basename(wc.source_path)}")
        else:
            self.lbl_source.config(text="File: no document open - names and stubs only")

        scanning = bool(getattr(studio, "_vba_scanning", False))
        if self._writing_vba:
            proc_name = self._pending[0].name if self._pending else "VBA"
            doc = os.path.basename(wc.source_path) if wc is not None else "the document"
            text, color = f"Updating '{proc_name}' signature in '{doc}' via COM...", C_ACCENT
        elif scanning:
            text, color = "Scanning VBA project via Office COM...", C_ACCENT
        elif getattr(studio, "_vba_scan_error", None):
            text, color = f"VBA scan failed: {studio._vba_scan_error} - click Scan VBA.", C_DANGER
        elif self._snapshot is not None:
            text = (
                f"{self._snapshot.host_app} COM: {len(self._snapshot.modules)} module(s) · "
                f"{len(self._assignable_procs())} Sub(s) that can be assigned"
            )
            color = C_SUCCESS_TEXT
        elif wc is not None:
            text, color = (
                "VBA not read yet - click Scan VBA, or type a macro name in the Properties tab.",
                C_TEXT_MUTED,
            )
        else:
            text, color = (
                "Open a macro-enabled document, then click Scan VBA to list its Subs "
                "(or type a macro name in the Properties tab).",
                C_TEXT_MUTED,
            )
        self.lbl_vba.config(text=text, fg=color)
        busy = scanning or self._writing_vba
        self.btn_scan.set_variant("primary" if (self._snapshot is None and wc is not None) else "chip")
        self.btn_scan.config(
            state="disabled" if busy or self._pending else "normal",
            text="Scanning..." if scanning else ("Rescan VBA" if self._snapshot is not None else "Scan VBA"),
        )

    def _rebuild_controls(self, target: RibbonNode | None) -> None:
        shown = list(_iter_macro_controls(self.studio.ribbon_model))
        if target not in shown:
            # A model rebuilt from XML has new node objects: match by ID, else take the first.
            target_id = target.node_id if target is not None else None
            target = next((n for n in shown if n.node_id == target_id), shown[0] if shown else None)

        self._controls = shown
        self.cbo_control.configure(values=[n.node_id for n in shown])
        if target is None:
            self.cbo_control.set("")
        else:
            self.cbo_control.current(shown.index(target))
        cur_macro = self._node_macro(target) if target is not None else ""
        if target is not self._node or (self._pending is None and cur_macro != self._last_node_macro):
            self._node = target
            self._last_node_macro = cur_macro
            self.cbo_sub.set(cur_macro)

    @staticmethod
    def _node_macro(node: RibbonNode) -> str:
        return node.attributes.get(macro_attr_key(node.node_type), "").strip()

    def _macro_state(self, node: RibbonNode) -> tuple[str, str, str]:
        """(state caption, colour, vault icon key) of the macro currently assigned to `node`."""
        current = self._node_macro(node)
        if not current:
            return "none", C_TEXT_MUTED, ""
        if self._snapshot is None:
            return "not verified", C_ACCENT, "macro_pending"
        proc = self._proc_by_key.get(current.lower())
        if proc is None or not proc.is_assignable:
            return "not in file VBA", C_DANGER, "macro_err"
        if self._signature_conflicts(proc, node):
            return "signature conflict", C_DANGER, "macro_err"
        plan = self._plan_for(proc, node)
        if plan.already_compatible:
            return "linked", C_SUCCESS, "macro_ok"
        if plan.can_update:
            return "needs signature update", C_WARNING, "macro_warn"
        return "not usable", C_DANGER, "macro_err"

    def _status_icon(self, key: str):
        """Vector status icon from UIIconVault, same size/look as the Explorer tree icons."""
        if not key:
            return ""
        icons = getattr(self.studio, "tree_icons", None) or UIIconVault.get_photos()
        return icons.get(key) or ""

    def _update_link(self) -> None:
        """Info row under the dropdowns: ID · Label · Macro state + name of the control."""
        node = self._node
        if node is None:
            self.lbl_ctrl_id.config(text="—")
            self.lbl_ctrl_label.config(text="—")
            self.lbl_macro_state.config(text="", image="", fg=C_TEXT_MUTED)
            self.lbl_macro_name.config(text="", fg=C_TEXT_MUTED)
        else:
            self.lbl_ctrl_id.config(text=node.node_id)
            self.lbl_ctrl_label.config(text=node.label or "(no label)")
            caption, color, icon = self._macro_state(node)
            self.lbl_macro_state.config(text=caption, fg=color, image=self._status_icon(icon))
            self.lbl_macro_name.config(text=self._node_macro(node), fg=color)
        self._update_buttons()

    def _update_buttons(self) -> None:
        """Assign needs a Sub from the file VBA; Clear needs a macro on the control."""
        busy = self._pending is not None or self._writing_vba
        node = self._node
        proc = self._selected_proc()
        can_assign = (
            not busy
            and node is not None
            and proc is not None
            and not self._signature_conflicts(proc, node)
        )
        can_clear = not busy and node is not None and bool(self._node_macro(node))
        self.btn_assign.config(state="normal" if can_assign else "disabled")
        self.btn_clear.config(state="normal" if can_clear else "disabled")

    # ------------------------------------------------------------------ Sub list
    def _assignable_procs(self) -> list[VbaProcedureInfo]:
        """Subs that can be Ribbon callbacks: Sub (not Function) in a standard module."""
        if self._snapshot is None:
            return []
        procs = [p for p in self._snapshot.all_procedures if p.is_assignable]
        procs.sort(
            key=lambda p: (0 if p.is_ribbon_callback else 1, p.module_name.lower(), p.name.lower())
        )
        return procs

    def _refresh_sub_values(self) -> None:
        dups = self._snapshot.duplicate_procedure_names if self._snapshot else set()
        self.cbo_sub.configure(values=[p.assignment_name(dups) for p in self._assignable_procs()])

    def _selected_proc(self) -> VbaProcedureInfo | None:
        proc = self._proc_by_key.get(self.cbo_sub.get().strip().lower())
        return proc if proc is not None and proc.is_assignable else None

    def _on_control_selected(self, _event=None) -> None:
        idx = self.cbo_control.current()
        if not 0 <= idx < len(self._controls):
            return
        node = self._controls[idx]
        if node is not self._node:
            self._node = node
            self.cbo_sub.set(self._node_macro(node))
            self._refresh_sub_values()
            self._show_code()
        self.studio.select_node_in_tree(node)

    # ------------------------------------------------------------------ code block
    def _module_source(self, module_name: str) -> str:
        if self._snapshot is None:
            return ""
        key = module_name.lower()
        return next((m.source_code for m in self._snapshot.modules if m.name.lower() == key), "")

    def _set_code(self, text: str) -> None:
        tw = self.txt_code
        tw.config(state="normal")
        tw.delete("1.0", tk.END)
        tw.insert("1.0", text)
        tw.config(state="disabled")
        self.code_highlighter.highlight()
        self.code_gutter.schedule_redraw()

    def _tag_lines(self, tag: str, first: int, last: int) -> None:
        self.txt_code.tag_add(tag, f"{first}.0", f"{last + 1}.0")
        self.txt_code.tag_lower(tag)

    def _scroll_to_line(self, line: int) -> None:
        self.txt_code.yview(f"{max(1, line - 2)}.0")

    def _show_code(self) -> None:
        self._update_link()
        if self._pending is not None:
            return
        node = self._node
        name = self.cbo_sub.get().strip()
        proc = self._selected_proc()
        if node is None:
            self._set_code(
                "' No control in this design calls a macro yet.\n"
                "' Add a Button, DropDown, EditBox... in the Explorer, then pick it above."
            )
            self.lbl_code_title.config(text="No control selected")
            self._set_badge("", C_TEXT_MUTED)
            return

        if proc is not None:
            source = self._module_source(proc.module_name)
            if source:
                self._set_code(source)
                self._tag_lines("sub_focus", proc.start_line, proc.end_line)
                self._scroll_to_line(proc.start_line)
            else:
                self._set_code(proc.code_snippet or proc.signature)
            self.lbl_code_title.config(
                text=f"{proc.module_name} · {proc.visibility} {proc.signature} · "
                f"lines {proc.start_line}-{proc.end_line}"
            )
            conflicts = self._signature_conflicts(proc, node)
            plan = self._plan_for(proc, node)
            if conflicts:
                self._set_badge(f"Also called by {conflicts[0].node_id}", C_DANGER, "macro_err")
            elif plan.already_compatible:
                self._set_badge(f"Signature OK for {node.node_id}", C_SUCCESS, "macro_ok")
            elif plan.can_update:
                self._set_badge("Signature needs update", C_WARNING, "macro_warn")
            else:
                self._set_badge("Not usable as callback", C_DANGER, "macro_err")
            return

        if not name:
            self._set_code(
                "' Pick a Sub from the file VBA in the list above.\n"
                "' (A Sub that is not written yet: Macro > Enter Macro Name... in the Explorer.)"
            )
            self.lbl_code_title.config(text=f"No macro assigned to '{node.label or node.node_id}'")
            self._set_badge("", C_TEXT_MUTED)
            return

        if not RE_MACRO_VALID.match(name):
            self._set_code(
                f"' '{name}' is not a valid VBA Sub name.\n"
                "' Use letters, digits and '_' (optionally ModuleName.SubName)."
            )
            self.lbl_code_title.config(text="Invalid Sub name")
            self._set_badge("Invalid name", C_DANGER, "macro_err")
            return

        self._set_code(generate_callback_stub(name, node.node_type, node.label or node.node_id))
        where = "Not in file VBA" if self._snapshot is not None else "VBA not read"
        self.lbl_code_title.config(
            text=f"{where} - generated stub: copy it into a Standard Module (Alt+F11)"
        )
        self._set_badge(
            where,
            C_DANGER if self._snapshot is not None else C_ACCENT,
            "macro_err" if self._snapshot is not None else "macro_pending",
        )

    def _set_badge(self, text: str, color: str, icon: str = "") -> None:
        self.lbl_badge.config(text=text, fg=color, image=self._status_icon(icon))

    def _plan_for(self, proc: VbaProcedureInfo, node: RibbonNode) -> VbaSignatureUpdatePlan:
        return plan_vba_signature_update(
            proc, control_type=node.node_type, source_code=self._module_source(proc.module_name)
        )

    # ------------------------------------------------------------------ actions
    def _set_status(self, text: str, color: str = C_TEXT_MUTED) -> None:
        self.lbl_status.config(text=text, fg=color)

    def _on_copy_code(self) -> None:
        code = self.txt_code.get("1.0", "end-1c").strip()
        if not code:
            return
        self.clipboard_clear()
        self.clipboard_append(code)
        self._set_status("Copied VBA code to clipboard.", C_SUCCESS_TEXT)

    def _on_rescan(self) -> None:
        if self._pending is not None or self._writing_vba:
            return
        self.studio.on_macro_manager_rescan()

    def _signature_conflicts(self, proc: VbaProcedureInfo, node: RibbonNode) -> list[RibbonNode]:
        """Other controls already calling `proc` that need a different callback signature."""
        names = {proc.name.lower(), f"{proc.module_name}.{proc.name}".lower()}
        group = signature_group(node.node_type)
        return [
            other
            for other in _iter_macro_controls(self.studio.ribbon_model)
            if other is not node
            and self._node_macro(other).lower() in names
            and signature_group(other.node_type) != group
        ]

    def _on_assign(self) -> None:
        node = self._node
        proc = self._selected_proc()
        if self._pending is not None or self._writing_vba or node is None or proc is None:
            return
        name = self.cbo_sub.get().strip()
        conflicts = self._signature_conflicts(proc, node)
        if conflicts:
            self.bell()
            used_by = ", ".join(c.node_id for c in conflicts)
            self._set_status(
                f"'{name}' is also called by {used_by}, which needs different parameters than "
                f"{node.node_id} - use a separate Sub.",
                C_DANGER,
            )
            return
        plan = self._plan_for(proc, node)
        if not plan.can_update:
            self.bell()
            self._set_status(plan.reason.replace("\n", " "), C_DANGER)
            return
        if not plan.already_compatible:
            self._show_signature_preview(plan, proc, name, node)
            return
        self.studio.assign_macro(node, name)
        self._set_status(
            f"Assigned {macro_attr_key(node.node_type)}='{name}' to '{node.node_id}'.",
            C_SUCCESS_TEXT,
        )

    def _on_clear(self) -> None:
        node = self._node
        if self._pending is not None or self._writing_vba or node is None:
            return
        if not self.studio.confirm_clear_macro(node, parent=self):
            return
        self.studio.assign_macro(node, "")
        self.cbo_sub.set("")
        self._refresh_sub_values()
        self._show_code()
        self._set_status(f"Cleared the macro of '{node.node_id}'.", C_TEXT_MUTED)

    # ------------------------------------------------------------------ signature preview
    def _show_signature_preview(
        self, plan: VbaSignatureUpdatePlan, proc: VbaProcedureInfo, name: str, node: RibbonNode
    ) -> None:
        source = self._module_source(proc.module_name)
        if source:
            base, first, last = source.splitlines(), plan.start_line, plan.decl_end_line
        else:
            base = plan.old_declaration.splitlines()
            first, last = 1, len(base)
        new_decl = plan.new_declaration.splitlines()
        self._pending = (proc, name, node)
        self._set_code("\n".join(base[:last] + new_decl + base[last:]))
        self._tag_lines("sig_old", first, last)
        self._tag_lines("sig_new", last + 1, last + len(new_decl))
        self._scroll_to_line(first)
        self.lbl_code_title.config(
            text=f"Preview · {proc.module_name} lines {first}-{last}: red = before, green = after"
        )

        wc = getattr(self.studio, "work_copy", None)
        doc = os.path.basename(wc.source_path) if wc is not None else "the document"
        notes = [
            f"Update '{proc.name}' for {node.node_id} in '{doc}' and assign '{name}'? "
            "The change is written to the file when you click Save."
        ]
        if plan.visibility_changed:
            notes.append("Visibility changes from Private to Public so the Ribbon can call it.")
        if plan.has_custom_params_warning:
            notes.append(
                "⚠ Existing parameters are replaced - check the Sub body and its other callers."
            )
        self.lbl_preview.config(text="\n".join(notes))
        self.preview_bar.pack(side="top", fill="x", pady=(0, 6), before=self.code_card)
        self._set_inputs_enabled(False)
        self._set_status("Review the change, then click 'Update & Assign' or Cancel.", C_WARNING)

    def _hide_preview(self) -> None:
        self._pending = None
        self.preview_bar.pack_forget()
        self._set_inputs_enabled(True)

    def _set_inputs_enabled(self, enabled: bool) -> None:
        self.cbo_control.config(state="readonly" if enabled else "disabled")
        self.cbo_sub.config(state="readonly" if enabled else "disabled")
        self._update_buttons()
        self._update_header()

    def _on_preview_cancel(self) -> None:
        if self._writing_vba:
            return
        self._hide_preview()
        self._show_code()
        self._set_status("Signature update cancelled - nothing was written.", C_TEXT_MUTED)

    def _on_preview_apply(self) -> None:
        if self._pending is None or self._writing_vba:
            return
        proc, name, node = self._pending
        path = self.studio._active_work_path()
        if not path or not os.path.exists(path):
            messagebox.showwarning(
                "Missing Office File",
                "Cannot update VBA code because no document is open.\n"
                "Open the macro-enabled document, then click Scan VBA.",
                parent=self,
            )
            return
        self._writing_vba = True
        self.btn_preview_apply.config(state="disabled")
        self.btn_preview_cancel.config(state="disabled")
        self._update_header()
        wc = getattr(self.studio, "work_copy", None)
        doc = os.path.basename(wc.source_path) if wc is not None else "the document"
        self._set_status(f"Updating '{proc.name}' signature in '{doc}' via COM...", C_ACCENT)
        run_vba_scan_async(
            self,
            path,
            lambda p: self._update_sig_fn(
                p,
                module_name=proc.module_name,
                procedure_name=proc.name,
                control_type=node.node_type,
            ),
            on_success=lambda res: self._on_signature_updated(res, node, name),
            on_error=self._on_signature_failed,
        )

    def _end_write(self) -> None:
        self._writing_vba = False
        self.btn_preview_apply.config(state="normal")
        self.btn_preview_cancel.config(state="normal")
        self._hide_preview()

    def _on_signature_updated(
        self, result: VbaSignatureUpdateResult, node: RibbonNode, name: str
    ) -> None:
        self._end_write()
        studio = self.studio
        if result.saved_to_disk:
            studio._on_vba_modified()
        studio._on_vba_snapshot_updated(result.snapshot)
        studio.assign_macro(node, name)
        self.cbo_sub.set(name)
        self._show_code()
        attr = macro_attr_key(node.node_type)
        wc = getattr(studio, "work_copy", None)
        doc = os.path.basename(wc.source_path) if wc is not None else "the file"
        msg = (
            f"Updated VBA signature '{result.procedure_name}' "
            f"& assigned {attr}='{name}' - click Save to write it to '{doc}'."
        )
        studio.set_message(
            msg,
            level="success",
            detail=(
                f"Procedure: {result.procedure_name}\nModule: [{result.module_name}]\n"
                f"Callback Attribute: {attr}='{name}'\n"
                f"File: {doc} (unsaved until Save)"
            ),
        )
        self._set_status(msg, C_SUCCESS_TEXT)

    def _on_signature_failed(self, exc: Exception) -> None:
        self._end_write()
        self._show_code()
        self._set_status(f"VBA signature update failed: {type(exc).__name__}", C_DANGER)
        show_vba_scan_error(self, exc)

    def _request_close(self) -> None:
        if self._writing_vba:
            self.bell()
            self._set_status(
                "Please wait - the VBA update is still saving the Office file...", C_DANGER
            )
            return
        if callable(self._on_close):
            self._on_close()


class MacroManagerDialog(tk.Toplevel):
    """Thin standalone Toplevel wrapper hosting `MacroManagerPane`."""

    def __init__(self, studio, node: RibbonNode | None = None, update_sig_fn=None):
        super().__init__(studio)
        self.withdraw()
        self.title("Macro Manager")
        self.configure(bg=C_BG_WINDOW)
        self.transient(studio)
        self.pane = MacroManagerPane(
            self,
            studio,
            node=node,
            update_sig_fn=update_sig_fn,
            on_close=self.destroy,
        )
        self.pane.pack(fill="both", expand=True, padx=10, pady=10)
        self.update_idletasks()
        w = max(720, int(self.winfo_reqwidth() * 1.15))
        h = max(600, self.winfo_reqheight())
        x = max(0, (self.winfo_screenwidth() - w) // 2)
        y = max(0, (self.winfo_screenheight() - h) // 2)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(640, 460)
        self.deiconify()
        self.lift()
        self.bind("<Escape>", lambda _e: self.pane._request_close())
        self.protocol("WM_DELETE_WINDOW", self.pane._request_close)

    @property
    def _writing_vba(self) -> bool:
        return self.pane.is_writing_vba()

    def refresh(self, select: RibbonNode | None = None) -> None:
        self.pane.refresh(select=select)

    def select_control(self, node: RibbonNode | None) -> None:
        self.pane.select_control(node)
        self.deiconify()
        self.lift()


def _bind_type_ahead(combo: FlatSelector) -> None:
    """Typing a letter / digit selects the next entry starting with it (like a native list)."""

    def _on_key(event):
        char = (event.char or "").lower()
        if len(char) != 1 or not char.isalnum() or str(combo.cget("state")) == "disabled":
            return None
        values = [str(v) for v in combo["values"]]
        start = combo.current()
        order = list(range(start + 1, len(values))) + list(range(0, start + 1))
        match = next((i for i in order if values[i].lower().startswith(char)), None)
        if match is not None and match != start:
            combo.current(match)
            combo.event_generate("<<ComboboxSelected>>")
        return "break"

    combo.bind("<KeyPress>", _on_key, add="+")


def _combobox(parent, state: str) -> FlatSelector:
    return FlatSelector(parent, font=("Segoe UI", 10), state=state)
