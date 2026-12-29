"""
Compact Data-Driven Property Inspector (`PropPane`).

Renders only the fields relevant to the selected `RibbonNode` using native `ttk` widgets,
with an inline DropDown/ComboBox items editor.
"""

from __future__ import annotations

import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Callable

from ..config import (
    C_BORDER,
    C_DANGER,
    C_FOCUS,
    C_PRIMARY,
    C_SELECT_BG,
    C_TEXT,
    C_TEXT_MUTED,
    C_TEXT_SECONDARY,
    FONT_UI,
    FONT_UI_TITLE,
)
from ..constants import (
    COMMON_BUILTIN_TABS,
    COMMON_ICONS,
    EXCEL_BUILTIN_RIBBON,
    OFFICE_2007_NS,
    OFFICE_2010_NS,
)
from ..models import RibbonNode, derive_node_id, safe_xml_id

_SIZE_TYPES = ("button", "toggleButton", "menu", "splitButton", "gallery", "dynamicMenu")
_ICON_TYPES = ("button", "toggleButton", "menu", "gallery", "dynamicMenu")
_DISPLAY_FLAG_TYPES = ("button", "toggleButton", "menu", "gallery", "dynamicMenu")
_SIZESTRING_TYPES = ("dropDown", "comboBox", "editBox")
_ITEM_CONTAINER_TYPES = ("dropDown", "comboBox", "gallery")
_NO_LABEL_TYPES = ("separator", "menuSeparator", "dialogBoxLauncher", "splitButton", "box", "buttonGroup")
_NO_TOOLTIP_TYPES = (
    "tab",
    "group",
    "separator",
    "menuSeparator",
    "item",
    "dialogBoxLauncher",
    "splitButton",
    "box",
    "buttonGroup",
)
_NO_KEYTIP_TYPES = ("separator", "menuSeparator", "dialogBoxLauncher", "item", "box", "buttonGroup")
_NAV_KEYS = frozenset(
    {
        "Up",
        "Down",
        "Left",
        "Right",
        "Return",
        "KP_Enter",
        "Tab",
        "ISO_Left_Tab",
        "Escape",
        "Shift_L",
        "Shift_R",
        "Control_L",
        "Control_R",
        "Alt_L",
        "Alt_R",
        "Home",
        "End",
    }
)
_SCHEMA_CHOICES = (
    ("Office 2010+ (customUI14.xml)", OFFICE_2010_NS),
    ("Office 2007 (customUI.xml)", OFFICE_2007_NS),
)
_BOOL_OPT = ("", "true", "false")
_BOX_STYLES = ("horizontal", "vertical")
_COMMON_ICONS_VALUES = ("",) + tuple(COMMON_ICONS)
_COMMON_ICONS_LOWER = tuple((ic, ic.lower()) for ic in COMMON_ICONS)


class PropPane(ttk.Frame):
    """Right-hand native ttk inspector bound to the currently selected tree node."""

    def __init__(self, master: tk.Misc, designer) -> None:
        super().__init__(master, padding=(4, 6, 6, 6))
        self.designer = designer
        self._node: RibbonNode | None = None
        self._pending_commits: list[Callable[[], None]] = []
        self._vars: list[tk.Variable] = []
        self._png_preview_photo: tk.PhotoImage | None = None
        self._png_thumb_cache: dict[bytes, tk.PhotoImage] = {}
        self._loading = False
        self._wheel_bind_id: str | None = None
        self._build_shell()

    # ------------------------------------------------------------------ shell
    def _build_shell(self) -> None:
        hdr = ttk.Frame(self)
        hdr.pack(side="top", fill="x", pady=(0, 5))
        self.lbl_title = ttk.Label(hdr, text="Properties", font=FONT_UI_TITLE, foreground=C_TEXT)
        self.lbl_title.pack(side="left")
        self.lbl_type = ttk.Label(hdr, text="", font=FONT_UI, foreground=C_PRIMARY)
        self.lbl_type.pack(side="right")

        ttk.Separator(self, orient="horizontal").pack(side="top", fill="x", pady=(0, 4))

        # Scrollable body for controls with many properties or inline items
        self._body_wrap = ttk.Frame(self)
        self._body_wrap.pack(side="top", fill="both", expand=True)

        self._canvas = tk.Canvas(self._body_wrap, highlightthickness=0, bd=0)
        self._sb = ttk.Scrollbar(self._body_wrap, orient="vertical", command=self._canvas.yview)
        self._canvas.configure(yscrollcommand=self._sb.set)
        self._canvas.pack(side="left", fill="both", expand=True)
        self._sb.pack(side="right", fill="y")

        self.form = ttk.Frame(self._canvas, padding=(2, 2, 6, 6))
        self._win_id = self._canvas.create_window((0, 0), window=self.form, anchor="nw")
        self.form.bind("<Configure>", self._sync_scrollregion)
        self._canvas.bind("<Configure>", self._sync_canvas_width)

        top = self.winfo_toplevel()
        self._wheel_bind_id = top.bind("<MouseWheel>", self._on_mousewheel, add="+")
        self._focus_bind_id = top.bind("<FocusIn>", self._on_body_focus, add="+")
        self.bind("<Destroy>", self._on_destroy)

    def _on_destroy(self, event) -> None:
        if event.widget is self and self._wheel_bind_id:
            try:
                self.winfo_toplevel().unbind("<MouseWheel>", self._wheel_bind_id)
                self.winfo_toplevel().unbind("<FocusIn>", self._focus_bind_id)
            except tk.TclError:
                pass
            self._wheel_bind_id = None

    def _on_body_focus(self, event) -> None:
        widget = event.widget
        if not self._is_descendant_of_body(widget):
            return

        def reveal() -> None:
            if not self.winfo_exists() or not widget.winfo_exists() or self.focus_get() != widget:
                return
            bounds = self._canvas.bbox("all")
            if not bounds:
                return
            top = widget.winfo_rooty() - self._canvas.winfo_rooty()
            bottom = top + widget.winfo_height()
            height = self._canvas.winfo_height()
            offset = self._canvas.canvasy(0)
            if top < 0:
                self._canvas.yview_moveto(max(0, offset + top - 6) / max(1, bounds[3]))
            elif bottom > height:
                self._canvas.yview_moveto(max(0, offset + bottom - height + 6) / max(1, bounds[3]))

        self.after_idle(reveal)

    def _sync_scrollregion(self, _event=None) -> None:
        self._canvas.configure(scrollregion=self._canvas.bbox("all"))

    def _sync_canvas_width(self, event) -> None:
        self._canvas.itemconfigure(self._win_id, width=event.width)

    def _is_descendant_of_body(self, widget: tk.Misc | None) -> bool:
        cur = widget
        while cur is not None:
            if cur is self._body_wrap:
                return True
            cur = getattr(cur, "master", None)
        return False

    def _on_mousewheel(self, event) -> str | None:
        if not self.winfo_exists():
            return None
        target = None
        if hasattr(event, "x_root") and hasattr(event, "y_root"):
            try:
                target = self.winfo_containing(event.x_root, event.y_root)
            except tk.TclError:
                target = None
        if target is None:
            target = getattr(event, "widget", None)
        if target is None or isinstance(target, tk.Listbox) or not self._is_descendant_of_body(target):
            return None
        bbox = self._canvas.bbox("all")
        if bbox and bbox[3] > self._canvas.winfo_height() and event.delta:
            steps = int(-event.delta / 120)
            if steps == 0:
                steps = -1 if event.delta > 0 else 1
            self._canvas.yview_scroll(steps, "units")
            return "break"
        return None

    # ------------------------------------------------------------------ public API
    def flush(self) -> None:
        """Commit any pending typed text edits before saving or switching selection."""
        if self._loading:
            return
        for fn in list(self._pending_commits):
            try:
                fn()
            except tk.TclError:
                pass

    def refresh(self, node: RibbonNode | None = None) -> None:
        target = node if node is not None else self.designer.selected_node
        if target is None:
            target = self.designer.ribbon_model

        self._loading = True
        self._node = target
        self._pending_commits.clear()
        self._vars.clear()
        self._png_preview_photo = None

        try:
            for child in self.form.winfo_children():
                child.destroy()

            self.update_header(target)
            self.form.columnconfigure(0, minsize=96, weight=0)
            self.form.columnconfigure(1, weight=1)

            if target.node_type == "root":
                self._render_root(target)
            else:
                self._render_node(target)

            self._canvas.yview_moveto(0)
        finally:
            self._loading = False

    # ------------------------------------------------------------------ header & helpers
    def update_header(self, node: RibbonNode) -> None:
        if node.node_type == "root":
            self.lbl_title.configure(text="Ribbon Document")
            self.lbl_type.configure(text=self.designer.xml_part_label)
            return

        self.lbl_title.configure(text=node.display_path())
        self.lbl_type.configure(text=f"<{node.node_type}>")

    def _add_entry_row(
        self,
        row: int,
        label: str,
        initial: str,
        on_commit: Callable[[str], None],
        *,
        readonly: bool = False,
        extra_btn: tuple[str, Callable[[], None]] | None = None,
    ) -> tuple[ttk.Entry, tk.StringVar]:
        ttk.Label(self.form, text=label, foreground=C_TEXT_SECONDARY).grid(
            row=row, column=0, sticky="w", padx=(0, 10), pady=4
        )
        var = tk.StringVar(value=initial)
        self._vars.append(var)
        last = {"val": initial}

        def commit(_e=None) -> None:
            if self._loading or readonly:
                return
            val = var.get().strip()
            if val != last["val"]:
                last["val"] = val
                on_commit(val)

        if extra_btn:
            box = ttk.Frame(self.form)
            box.grid(row=row, column=1, sticky="ew", pady=3)
            ent = ttk.Entry(box, textvariable=var, state="readonly" if readonly else "normal")
            ent.pack(side="left", fill="x", expand=True)
            ttk.Button(box, text=extra_btn[0], width=7, command=extra_btn[1]).pack(side="left", padx=(4, 0))
        else:
            ent = ttk.Entry(self.form, textvariable=var, state="readonly" if readonly else "normal")
            ent.grid(row=row, column=1, sticky="ew", pady=3)

        if not readonly:
            ent.bind("<FocusOut>", commit)
            ent.bind("<Return>", commit)
            self._pending_commits.append(commit)
        return ent, var

    def _add_combo_row(
        self,
        row: int,
        label: str,
        initial: str,
        values: list[str] | tuple[str, ...],
        on_commit: Callable[[str], None],
        *,
        readonly: bool = False,
    ) -> tuple[ttk.Combobox, tk.StringVar]:
        ttk.Label(self.form, text=label, foreground=C_TEXT_SECONDARY).grid(
            row=row, column=0, sticky="w", padx=(0, 10), pady=4
        )
        var = tk.StringVar(value=initial)
        self._vars.append(var)
        last = {"val": initial}

        def commit(_e=None) -> None:
            if self._loading:
                return
            val = var.get().strip()
            if val != last["val"]:
                last["val"] = val
                on_commit(val)

        cb = ttk.Combobox(
            self.form,
            textvariable=var,
            values=list(values),
            state="readonly" if readonly else "normal",
        )
        cb.grid(row=row, column=1, sticky="ew", pady=3)
        cb.bind("<<ComboboxSelected>>", commit)
        if not readonly:
            cb.bind("<FocusOut>", commit)
            cb.bind("<Return>", commit)
            self._pending_commits.append(commit)
        return cb, var

    # ------------------------------------------------------------------ root form
    def _render_root(self, node: RibbonNode) -> None:
        r = 0
        # Schema selector
        cur_ns = self.designer.xml_namespace
        cur_label = next((lbl for lbl, ns in _SCHEMA_CHOICES if ns == cur_ns), _SCHEMA_CHOICES[0][0])
        ns_by_label = {lbl: ns for lbl, ns in _SCHEMA_CHOICES}

        self._add_combo_row(
            r,
            "XML Schema",
            cur_label,
            [lbl for lbl, _ in _SCHEMA_CHOICES],
            lambda lbl: self.designer.set_xml_namespace(ns_by_label[lbl]),
            readonly=True,
        )
        r += 1

        # startFromScratch
        sfs_var = tk.BooleanVar(
            value=node.preserved_blocks.get("ribbon_attribs", {}).get("startFromScratch") == "true"
        )
        self._vars.append(sfs_var)
        ttk.Label(self.form, text="Hide Built-in", foreground=C_TEXT_SECONDARY).grid(
            row=r, column=0, sticky="w", padx=(0, 10), pady=4
        )
        ttk.Checkbutton(
            self.form,
            text="startFromScratch (hide default Office tabs)",
            variable=sfs_var,
            command=lambda: self.designer.apply_start_from_scratch(sfs_var.get()),
        ).grid(row=r, column=1, sticky="w", pady=4)
        r += 1

        ttk.Separator(self.form, orient="horizontal").grid(row=r, column=0, columnspan=2, sticky="ew", pady=8)
        r += 1

        # Document metadata summary
        file_text = self.designer.file_path or "(No Office file opened yet — use File ▸ Open)"
        self._add_info_row(r, "Document", os.path.basename(file_text) if self.designer.file_path else file_text)
        r += 1
        if self.designer.file_path:
            self._add_info_row(r, "Folder", os.path.dirname(self.designer.file_path))
            r += 1
            host = (self.designer.detected_host or "office").capitalize()
            if self.designer.is_macro_enabled is True:
                host = f"{host} (Macro-enabled)"
            elif self.designer.is_macro_enabled is False:
                host = f"{host} (Macro-free — VBA macros will not run)"
            self._add_info_row(r, "Host App", host)
            r += 1

        self._add_info_row(r, "Custom PNGs", f"{len(self.designer.custom_icons)} embedded")
        r += 1

        preserved = node.active_preserved_tags()
        if preserved:
            self._add_info_row(r, "Preserved XML", ", ".join(preserved) + " (kept on Save)")
            r += 1

    def _add_info_row(self, row: int, label: str, value: str) -> None:
        ttk.Label(self.form, text=label, foreground=C_TEXT_MUTED).grid(
            row=row, column=0, sticky="w", padx=(0, 8), pady=2
        )
        ttk.Label(self.form, text=value, wraplength=340, justify="left").grid(
            row=row, column=1, sticky="w", pady=2
        )

    # ------------------------------------------------------------------ node form
    def _render_node(self, node: RibbonNode) -> None:
        r = 0
        ntype = node.node_type
        parent_type = node.parent.node_type if node.parent else ""
        is_builtin = "idMso" in node.attributes or "idQ" in node.attributes
        is_split_menu = ntype == "menu" and parent_type == "splitButton"

        if ntype == "dialogBoxLauncher":
            ttk.Label(
                self.form,
                text=(
                    "Group Dialog Box Launcher container.\n"
                    "Select its child <button> to edit ScreenTip and Tooltip. "
                    "Use its Event row for the macro callback."
                ),
                foreground=C_TEXT_MUTED,
                wraplength=360,
                justify="left",
            ).grid(row=0, column=0, columnspan=2, sticky="w", pady=4)
            return

        # 1. Label / Title
        if ntype not in _NO_LABEL_TYPES and not is_builtin and not is_split_menu:
            self._add_entry_row(
                r,
                "Label",
                node.label,
                lambda v, n=node: self.designer.apply_node_label(n, v),
            )
            r += 1
        elif ntype == "menuSeparator":
            self._add_entry_row(
                r,
                "Title",
                node.attributes.get("title", ""),
                lambda v, n=node: self.designer.apply_node_attr(n, "title", v),
            )
            r += 1

        # 2. ID / idMso
        if is_builtin:
            key = "idMso" if "idMso" in node.attributes else "idQ"
            self._add_entry_row(r, f"Built-in {key}", node.attributes.get(key, ""), lambda _v: None, readonly=True)
            r += 1
        else:
            self._add_entry_row(
                r,
                "Control ID",
                node.node_id,
                lambda v, n=node: self.designer.apply_node_id(n, v),
                extra_btn=("Auto", lambda n=node: self._auto_derive_id(n)),
            )
            r += 1

        # 2b. Box Style for <box>
        if ntype == "box":
            self._add_combo_row(
                r,
                "Box Style",
                node.attributes.get("boxStyle", "horizontal"),
                _BOX_STYLES,
                lambda v, n=node: self.designer.apply_node_attr(n, "boxStyle", v),
                readonly=True,
            )
            r += 1

        # Position relative to a built-in tab or group
        if ntype in ("tab", "group"):
            r = self._render_position(r, node)

        if ntype in _DISPLAY_FLAG_TYPES:
            self._add_combo_row(
                r, "Show Label", node.attributes.get("showLabel", ""), _BOOL_OPT,
                lambda v, n=node: self.designer.apply_node_attr(n, "showLabel", v), readonly=True,
            )
            r += 1

        # Size (Large / Normal — only valid directly inside <group> in customUI14.xsd)
        if ntype in _SIZE_TYPES and parent_type == "group":
            ttk.Label(self.form, text="Size", foreground=C_TEXT_SECONDARY).grid(
                row=r, column=0, sticky="w", padx=(0, 10), pady=4
            )
            sz_frame = ttk.Frame(self.form)
            sz_frame.grid(row=r, column=1, sticky="w", pady=3)
            size_var = tk.StringVar(value=node.attributes.get("size", "normal"))
            self._vars.append(size_var)
            for val, lbl in (("large", "Large"), ("normal", "Normal")):
                ttk.Radiobutton(
                    sz_frame,
                    text=lbl,
                    value=val,
                    variable=size_var,
                    command=lambda v=val, n=node: self.designer.apply_node_attr(n, "size", v),
                ).pack(side="left", padx=(0, 12))
            r += 1

        if ntype in _SIZESTRING_TYPES:
            self._add_entry_row(
                r, "Size String", node.attributes.get("sizeString", ""),
                lambda v, n=node: self.designer.apply_node_attr(n, "sizeString", v),
            )
            r += 1

        # Icon (imageMso + Custom PNG)
        if ntype in _ICON_TYPES and not is_split_menu:
            cur_mso = node.attributes.get("imageMso", "")
            cb_mso, mso_var = self._add_combo_row(
                r,
                "Icon (imageMso)",
                cur_mso,
                _COMMON_ICONS_VALUES,
                lambda v, n=node: self.designer.apply_node_icon_mso(n, v),
            )
            # Lightweight live filter when typing in imageMso combobox
            last_typed = {"q": cur_mso.strip().lower()}

            def filter_icons(e=None) -> None:
                if e is not None and e.keysym in _NAV_KEYS:
                    return
                if not cb_mso.winfo_exists():
                    return
                typed = mso_var.get().strip().lower()
                if typed == last_typed["q"]:
                    return
                last_typed["q"] = typed
                if typed:
                    values: tuple[str, ...] | list[str] = [""] + [
                        ic for ic, low in _COMMON_ICONS_LOWER if typed in low
                    ]
                else:
                    values = _COMMON_ICONS_VALUES
                cb_mso.configure(values=values)

            cb_mso.bind("<KeyRelease>", filter_icons)
            r += 1

            # Custom PNG row
            ttk.Label(self.form, text="Custom PNG", foreground=C_TEXT_SECONDARY).grid(
                row=r, column=0, sticky="w", padx=(0, 10), pady=4
            )
            png_box = ttk.Frame(self.form)
            png_box.grid(row=r, column=1, sticky="ew", pady=3)

            cur_img = node.attributes.get("image", "")
            if cur_img and cur_img in self.designer.custom_icons:
                raw = self.designer.custom_icons[cur_img]
                self._try_show_png_thumb(png_box, raw)
                info = f"{cur_img} ({len(raw) // 1024 or 1} KB)"
                ttk.Label(png_box, text=info).pack(side="left", padx=(0, 6))
            elif cur_img:
                ttk.Label(png_box, text=f"{cur_img} (missing image)", foreground=C_DANGER).pack(
                    side="left", padx=(0, 6)
                )
            else:
                ttk.Label(png_box, text="(none)", foreground=C_TEXT_MUTED).pack(side="left", padx=(0, 6))

            ttk.Button(png_box, text="Browse...", width=9, command=lambda n=node: self._browse_png(n)).pack(
                side="left", padx=(0, 3)
            )
            ttk.Button(
                png_box,
                text="Pick...",
                width=7,
                state="normal" if self.designer.custom_icons else "disabled",
                command=lambda n=node: self._pick_existing_png(n),
            ).pack(side="left", padx=(0, 3) if cur_img else (0, 0))
            if cur_img:
                ttk.Button(
                    png_box,
                    text="Clear",
                    width=6,
                    command=lambda n=node: self.designer.clear_node_icon(n),
                ).pack(side="left")
            r += 1

        if ntype in _DISPLAY_FLAG_TYPES:
            self._add_combo_row(
                r, "Show Image", node.attributes.get("showImage", ""), _BOOL_OPT,
                lambda v, n=node: self.designer.apply_node_attr(n, "showImage", v), readonly=True,
            )
            r += 1

        # Help text and keyboard access
        if ntype not in _NO_KEYTIP_TYPES and ntype not in ("tab", "group", "splitButton") and not is_split_menu:
            self._add_entry_row(
                r, "ScreenTip", node.attributes.get("screentip", ""),
                lambda v, n=node: self.designer.apply_node_attr(n, "screentip", v),
            )
            r += 1

        if ntype not in _NO_TOOLTIP_TYPES and not is_split_menu:
            self._add_entry_row(
                r,
                "Tooltip",
                node.attributes.get("supertip", ""),
                lambda v, n=node: self.designer.apply_node_attr(n, "supertip", v),
            )
            r += 1

        if ntype not in _NO_KEYTIP_TYPES and not is_split_menu:
            self._add_entry_row(
                r, "KeyTip", node.attributes.get("keytip", ""),
                lambda v, n=node: self.designer.apply_node_attr(n, "keytip", v),
            )
            r += 1

        # Inline Items editor for DropDown / ComboBox / Gallery
        if ntype in _ITEM_CONTAINER_TYPES:
            r = self._render_items_editor(r, node)

    def _render_position(self, row: int, node: RibbonNode) -> int:
        after = node.attributes.get("insertAfterMso", "")
        before = node.attributes.get("insertBeforeMso", "")
        mode = "After" if after else ("Before" if before else "Default")
        target = after or before
        choices = self._builtin_tab_ids() if node.node_type == "tab" else self._builtin_group_ids(node)

        ttk.Label(self.form, text="Position", foreground=C_TEXT_SECONDARY).grid(
            row=row, column=0, sticky="w", padx=(0, 10), pady=4
        )
        wrap = ttk.Frame(self.form)
        wrap.grid(row=row, column=1, sticky="ew", pady=3)
        mode_var = tk.StringVar(value=mode)
        target_var = tk.StringVar(value=target)
        self._vars.extend((mode_var, target_var))
        mode_combo = ttk.Combobox(wrap, textvariable=mode_var, values=("Default", "After", "Before"),
                                  state="readonly", width=9)
        mode_combo.pack(side="left", padx=(0, 4))
        target_combo = ttk.Combobox(wrap, textvariable=target_var, values=choices,
                                    state="disabled" if mode == "Default" else "normal")
        target_combo.pack(side="left", fill="x", expand=True)

        def commit(_event=None) -> None:
            if self._loading:
                return
            chosen = mode_var.get()
            value = target_var.get().strip() if chosen != "Default" else ""
            key = "insertAfterMso" if chosen == "After" else (
                "insertBeforeMso" if chosen == "Before" else None
            )
            self.designer.apply_node_position(node, key, value)

        def change_mode(_event=None) -> None:
            if mode_var.get() == "Default":
                target_var.set("")
                target_combo.configure(state="disabled")
            else:
                target_combo.configure(state="normal")
            commit()

        mode_combo.bind("<<ComboboxSelected>>", change_mode)
        target_combo.bind("<<ComboboxSelected>>", commit)
        target_combo.bind("<FocusOut>", commit)
        target_combo.bind("<Return>", commit)
        self._pending_commits.append(commit)
        return row + 1

    def _render_items_editor(self, row: int, node: RibbonNode) -> int:
        ttk.Separator(self.form, orient="horizontal").grid(row=row, column=0, columnspan=2, sticky="ew", pady=(6, 4))
        row += 1

        ttk.Label(self.form, text="Items", foreground=C_TEXT_SECONDARY).grid(
            row=row, column=0, sticky="nw", padx=(0, 10), pady=4
        )
        wrap = ttk.Frame(self.form)
        wrap.grid(row=row, column=1, sticky="ew", pady=3)

        items = [ch for ch in node.children if ch.node_type == "item"]
        lb = tk.Listbox(
            wrap,
            height=4,
            activestyle="none",
            exportselection=False,
            font=FONT_UI,
            bg="#FFFFFF",
            fg=C_TEXT,
            selectbackground=C_SELECT_BG,
            selectforeground=C_TEXT,
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=C_BORDER,
            highlightcolor=C_FOCUS,
        )
        for it in items:
            lb.insert("end", f"{it.label or it.node_id}  [{it.node_id}]")
        if items:
            lb.selection_set(0)
            lb.activate(0)
        # Match visible top/bottom edges of the 3-button column (1px inset aligns with vista button outer border)
        lb.pack(side="left", fill="both", expand=True, pady=1)
        if len(items) > 4:
            sb = ttk.Scrollbar(wrap, orient="vertical", command=lb.yview)
            lb.configure(yscrollcommand=sb.set)
            sb.pack(side="left", fill="y", pady=1)

        btns = ttk.Frame(wrap)
        btns.pack(side="left", fill="y", padx=(4, 0))

        def selected_item() -> RibbonNode | None:
            sel = lb.curselection()
            if not sel or sel[0] >= len(items):
                return None
            return items[sel[0]]

        def add_item() -> None:
            self.flush()
            lbl = self.designer.ask_text("Add Item", "Item label:")
            if lbl and lbl.strip():
                self.designer.add_dropdown_item(node, lbl.strip())

        def rename_item() -> None:
            it = selected_item()
            if it is None:
                return
            self.flush()
            lbl = self.designer.ask_text(
                "Rename Item", "New item label:", initialvalue=it.label
            )
            if lbl is not None and lbl.strip():
                self.designer.apply_node_label(it, lbl.strip())
                self.refresh(node)

        def delete_item() -> None:
            it = selected_item()
            if it is not None:
                self.designer.delete_specific_node(it, keep_selected=node)

        btn_add = ttk.Button(btns, text="+ Add", width=7, command=add_item)
        btn_add.pack(fill="x", pady=(0, 2))
        btn_rename = ttk.Button(btns, text="Rename", width=7, command=rename_item)
        btn_rename.pack(fill="x", pady=(0, 2))
        btn_delete = ttk.Button(btns, text="Delete", width=7, command=delete_item)
        btn_delete.pack(fill="x")

        def sync_item_btns(_e=None) -> None:
            has_sel = selected_item() is not None
            for b in (btn_rename, btn_delete):
                if has_sel:
                    b.state(["!disabled"])
                else:
                    b.state(["disabled", "!alternate"])

        lb.bind("<<ListboxSelect>>", sync_item_btns)
        lb.bind("<Delete>", lambda _e: (delete_item(), "break")[1])
        lb.bind("<Double-Button-1>", lambda _e: (rename_item(), "break")[1])
        sync_item_btns()
        return row + 1

    # ------------------------------------------------------------------ actions
    def _auto_derive_id(self, node: RibbonNode) -> None:
        self.flush()
        used = self.designer.collect_all_ids(exclude=node)
        source = node.label
        if not source:
            if node.node_type == "menuSeparator":
                source = node.attributes.get("title", "")
            elif node.node_type == "splitButton":
                source = next((ch.label for ch in node.children if ch.label), "")
            elif node.node_type == "menu" and node.parent and node.parent.node_type == "splitButton":
                source = next((ch.label for ch in node.parent.children if ch.label), "")
        new_id = derive_node_id(node.node_type, source or node.node_id, used)
        if new_id and new_id != node.node_id:
            self.designer.apply_node_id(node, new_id, refresh_inspector=True)

    def _browse_png(self, node: RibbonNode) -> None:
        self.flush()
        path = filedialog.askopenfilename(
            parent=self.winfo_toplevel(),
            title="Select Custom PNG Icon",
            filetypes=[("PNG Images", "*.png"), ("All Files", "*.*")],
        )
        if not path:
            return
        try:
            with open(path, "rb") as fh:
                data = fh.read()
        except OSError as exc:
            messagebox.showerror("Read PNG Failed", str(exc), parent=self.winfo_toplevel())
            return

        if not self._confirm_png(node, data):
            return

        stem = os.path.splitext(os.path.basename(path))[0]
        base_id = safe_xml_id(stem, prefix="ico_")
        icon_id = base_id
        suffix = 2
        while icon_id in self.designer.custom_icons and self.designer.custom_icons[icon_id] != data:
            icon_id = f"{base_id}_{suffix}"
            suffix += 1
        self.designer.attach_custom_png(node, icon_id, data)

    def _pick_existing_png(self, node: RibbonNode) -> None:
        self.flush()
        keys = sorted(self.designer.custom_icons.keys())
        if not keys:
            return
        cur_img = node.attributes.get("image", "")
        initial_index = keys.index(cur_img) if cur_img in keys else 0
        labels = [f"{k} ({max(1, len(self.designer.custom_icons[k]) // 1024)} KB)" for k in keys]
        idx = self.designer.ask_choice(
            "Select Embedded PNG",
            "Choose an embedded custom PNG icon:",
            labels,
            initial_index=initial_index,
            ok_text="Use",
        )
        if idx is None or not (0 <= idx < len(keys)):
            return
        icon_id = keys[idx]
        if node.attributes.get("image") == icon_id and "imageMso" not in node.attributes:
            return
        data = self.designer.custom_icons[icon_id]
        if self._confirm_png(node, data):
            self.designer.attach_custom_png(node, icon_id, data)

    def _confirm_png(self, node: RibbonNode, data: bytes) -> bool:
        try:
            image = tk.PhotoImage(master=self, data=data, format="png")
        except tk.TclError:
            messagebox.showerror(
                "Invalid PNG", "Cannot read this PNG image. Choose a valid PNG file.",
                parent=self.winfo_toplevel(),
            )
            return False

        width, height = image.width(), image.height()
        size = node.attributes.get("size", "normal")
        recommended = 32 if size == "large" else 16
        if width == height == recommended:
            return True
        shape = " and is not square" if width != height else ""
        return messagebox.askyesno(
            "Custom PNG Icon",
            f"This image is {width} × {height} px{shape}.\n"
            f"The recommended size for a {size} control is {recommended} × {recommended} px.\n\n"
            "Use this image anyway?",
            parent=self.winfo_toplevel(), icon="warning",
        )

    def png_thumbnail(self, data: bytes) -> tk.PhotoImage | None:
        """Return a centered 24px thumbnail for Properties and Custom Icons."""
        if data in self._png_thumb_cache:
            return self._png_thumb_cache[data]
        try:
            image = tk.PhotoImage(data=data, master=self, format="png")
            factor = (max(image.width(), image.height()) + 23) // 24
            if factor > 1:
                image = image.subsample(factor, factor)
            thumb = tk.PhotoImage(master=self, width=24, height=24)
            x, y = (24 - image.width()) // 2, (24 - image.height()) // 2
            self.tk.call(str(thumb), "copy", str(image), "-to", x, y)
        except tk.TclError:
            return None
        if len(self._png_thumb_cache) >= 32:
            self._png_thumb_cache.clear()
        self._png_thumb_cache[data] = thumb
        return thumb

    def _try_show_png_thumb(self, parent: ttk.Frame, data: bytes) -> None:
        self._png_preview_photo = self.png_thumbnail(data)
        if self._png_preview_photo is not None:
            ttk.Label(parent, image=self._png_preview_photo).pack(side="left", padx=(0, 6))

    def _builtin_tab_ids(self) -> list[str]:
        if self.designer.detected_host in (None, "excel"):
            return [t[0] for t in EXCEL_BUILTIN_RIBBON]
        return [t[0] for t in COMMON_BUILTIN_TABS]

    def _builtin_group_ids(self, group_node: RibbonNode) -> list[str]:
        parent = group_node.parent
        tab_mso = parent.attributes.get("idMso") if parent else None
        if not tab_mso:
            return []
        for t_id, _lbl, groups in EXCEL_BUILTIN_RIBBON:
            if t_id == tab_mso:
                return [g[0] for g in groups]
        return []
