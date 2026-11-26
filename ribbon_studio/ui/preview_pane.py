"""
Live Preview window (Tools > Live Preview): draws the Ribbon described by the XML Editor
(customUI), laid out by `core.ribbon_preview` with Office's RibbonX rules. Clicking a custom
tab / group / control selects the matching node in the Visual Tree.
"""

import io
import tkinter as tk
from tkinter import font as tkfont, ttk

from PIL import Image, ImageTk

from ..config import (
    C_ACCENT,
    C_BG_CARD,
    C_BG_WINDOW,
    C_BORDER,
    C_CHIP_BG,
    C_CHIP_HOVER,
    C_DANGER,
    C_ERROR_BG,
    C_SUCCESS,
    C_SURFACE_MUTED,
    C_SURFACE_SUBTLE,
    C_TEXT_DISABLED,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_WARNING,
    FONT_UI_BODY,
)
from ..core.ribbon_preview import PvColumn, PvControl, PvGroup, PvRibbon, PvRow, PvTab
from .icons import UIIconVault
from .widgets import SmartHoverTooltip, set_window_redraw

ROW_H = 22  # one normal-size control row; Office stacks 3 rows per column
BAND_H = ROW_H * 3 + 6
LARGE_LABEL_WRAP = 66
DEFAULT_SIZE_STRING = "WWWWWWWWWW"
_BG = C_BG_CARD
_BUILTIN_BG = C_SURFACE_MUTED
_DISABLED_FG = C_TEXT_DISABLED
_MENU_LIKE = ("menu", "splitButton", "gallery", "dynamicMenu")

# Generic icon per control type (UIIconVault key)
_TYPE_ICON = {
    "button": "button",
    "toggleButton": "togglebutton",
    "splitButton": "button",
    "menu": "menu",
    "dynamicMenu": "menu",
    "gallery": "image",
    "checkBox": "check_off",
    "dropDown": "dropdown",
    "comboBox": "dropdown",
    "editBox": "editbox",
}
# imageMso name fragment -> closest generic vault icon (Office's own bitmaps are not available)
_MSO_HINTS = (
    ("filesave", "save"),
    ("fileopen", "open_file"),
    ("copy", "copy"),
    ("refresh", "sync"),
    ("sync", "sync"),
    ("delete", "delete"),
    ("find", "search"),
    ("filter", "search"),
    ("zoom", "search"),
    ("happyface", "star"),
    ("star", "star"),
    ("lock", "shield"),
    ("protect", "shield"),
    ("picture", "image"),
    ("chart", "image"),
    ("macro", "macro"),
    ("visualbasic", "macro"),
    ("clear", "clear"),
    ("rename", "rename"),
    ("check", "validate"),
)


def _mso_icon_key(name: str) -> str | None:
    low = name.lower()
    return next((key for frag, key in _MSO_HINTS if frag in low), None)


def _display_label(item) -> str:
    return f"{item.label_dynamic}()" if item.label_dynamic else item.label


class LivePreviewDialog(tk.Toplevel):
    """
    Live Preview in its own non-modal window: a wide, short rectangle that fits the drawn
    Ribbon. It follows the XML Editor while open; clicking a control selects it in the tree.
    """

    def __init__(self, studio):
        super().__init__(studio)
        self.withdraw()
        self.title("Live Preview")
        self.configure(bg=C_BG_WINDOW)
        self.transient(studio)
        card = tk.Frame(
            self, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1, padx=12, pady=6
        )
        card.pack(fill="both", expand=True, padx=10, pady=10)
        self.pane = LivePreviewPane(
            card, ui_icons=studio.ui_icons, on_select_key=studio.select_node_by_key
        )
        self.pane.pack(fill="both", expand=True)
        self.bind("<Escape>", lambda _e: self.destroy())

    def fit(self) -> None:
        """Size the window to the drawn Ribbon (scrolls sideways beyond 85% of the screen)."""
        self.update_idletasks()
        scale = self.winfo_fpixels("1i") / 96
        band_w = self.pane.preview_band.winfo_reqwidth()
        width = max(int(720 * scale), min(band_w, int(self.winfo_screenwidth() * 0.85)))
        self.pane.preview_canvas.configure(width=width)
        self.update_idletasks()
        master = self.master
        w, h = self.winfo_reqwidth(), self.winfo_reqheight()
        x = master.winfo_rootx() + max(0, (master.winfo_width() - w) // 2)
        y = master.winfo_rooty() + max(0, (master.winfo_height() - h) // 2)
        self.geometry(f"+{x}+{y}")  # position only: the window keeps its natural size
        if self.state() == "withdrawn":
            self.deiconify()


def _pack_ordered(widget: tk.Widget, prev: tk.Widget | None, parent: tk.Misc, **pack_kw) -> tk.Widget:
    """Pack `widget` cleanly right after `prev` (or first in `parent` when `prev` is None)."""
    if prev is not None:
        pack_kw["after"] = prev
    else:
        slaves = parent.pack_slaves()
        if slaves and slaves[0] is not widget:
            pack_kw["before"] = slaves[0]
    widget.pack(**pack_kw)
    return widget


class _SlotPool:
    """Reusable pool of Tk widget slots owned by a fixed parent container."""

    def __init__(self, factory) -> None:
        self._factory = factory
        self._items: list[dict] = []
        self._used = 0

    def reset(self) -> None:
        self._used = 0

    def acquire(self) -> dict:
        idx = self._used
        self._used += 1
        if idx < len(self._items):
            return self._items[idx]
        slot = self._factory()
        self._items.append(slot)
        return slot

    def hide_unused(self) -> None:
        for slot in self._items[self._used :]:
            slot["hide"]()
        self._used = 0


class LivePreviewPane(tk.Frame):
    """Simulated Office Ribbon built from the XML Editor content using pooled widget slots."""

    def __init__(self, master, ui_icons: dict, on_select_key):
        super().__init__(master, bg=C_BG_CARD)
        self.ui_icons = ui_icons
        self.on_select_key = on_select_key
        self._shown: PvRibbon | None = None
        self._custom_images: dict[str, bytes] = {}
        self._host_label = "Excel"
        self._active_tab_key: str = ""
        self._photo_cache: dict[tuple, ImageTk.PhotoImage] = {}
        self._font = tkfont.Font(family="Segoe UI", size=9)
        self._tooltip = SmartHoverTooltip(self)
        self._build()
        self._init_pools()

    # ------------------------------------------------------------------ frame
    def _build(self) -> None:
        info_bar = tk.Frame(self, bg=C_BG_CARD, pady=4)
        info_bar.pack(fill="x")
        tk.Label(
            info_bar,
            text="Ribbon drawn from the XML Editor (customUI) with Office layout rules:",
            font=("Segoe UI", 9),
            bg=C_BG_CARD,
            fg=C_TEXT_MUTED,
        ).pack(side="left")
        self.lbl_summary = tk.Label(
            info_bar, text="", font=("Segoe UI", 9), bg=C_BG_CARD, fg=C_TEXT_MUTED
        )
        self.lbl_summary.pack(side="right")

        self.banner = tk.Label(
            self,
            text="",
            font=FONT_UI_BODY,
            bg=C_ERROR_BG,
            fg=C_DANGER,
            anchor="w",
            justify="left",
            padx=8,
            pady=4,
        )

        self.preview_card = tk.Frame(
            self, bg=C_SURFACE_SUBTLE, highlightbackground=C_BORDER, highlightthickness=1, padx=8, pady=8
        )
        self.preview_card.pack(fill="both", expand=True)

        self.qat_bar = tk.Frame(self.preview_card, bg=C_SURFACE_SUBTLE)
        self.preview_tab_strip = tk.Frame(self.preview_card, bg=C_CHIP_BG, height=28)
        self.preview_tab_strip.pack(fill="x")

        band_outer = tk.Frame(
            self.preview_card, bg=_BG, highlightbackground=C_CHIP_HOVER, highlightthickness=1
        )
        band_outer.pack(fill="x", pady=(2, 0))
        self.preview_canvas = tk.Canvas(
            band_outer, bg=_BG, bd=0, highlightthickness=0, height=BAND_H + 40
        )
        sb_x = ttk.Scrollbar(
            band_outer,
            orient="horizontal",
            command=self.preview_canvas.xview,
            style="Horizontal.TScrollbar",
        )
        self.preview_canvas.configure(xscrollcommand=sb_x.set)
        self.preview_canvas.pack(side="top", fill="x")
        sb_x.pack(side="bottom", fill="x")

        self.preview_band = tk.Frame(self.preview_canvas, bg=_BG, padx=6, pady=4)
        self.preview_canvas.create_window((0, 0), window=self.preview_band, anchor="nw")
        self.preview_band.bind("<Configure>", self._sync_scroll)

        self.badges = tk.Frame(self.preview_card, bg=C_SURFACE_SUBTLE)
        self.badges.pack(fill="x", pady=(6, 0))

    def _sync_scroll(self, _event=None) -> None:
        self.preview_canvas.configure(scrollregion=self.preview_canvas.bbox("all"))
        self.preview_canvas.configure(height=max(BAND_H + 40, self.preview_band.winfo_reqheight()))

    # ------------------------------------------------------------------ public
    def update_preview(
        self, ribbon: PvRibbon, custom_images: dict[str, bytes], host_label: str = "Excel"
    ) -> None:
        """Draw `ribbon`; on XML errors keep the last valid drawing under a red banner."""
        self._custom_images = custom_images
        self._host_label = host_label
        if ribbon.errors:
            kept = " - showing the last valid XML." if self._shown is not None else ""
            self.banner.config(text=f"{ribbon.errors[0]}{kept}")
            self.banner.pack(fill="x", pady=(0, 4), before=self.preview_card)
            if self._shown is None:
                self._render(PvRibbon())
            return
        self.banner.pack_forget()
        self._shown = ribbon
        self._render(ribbon)

    # ------------------------------------------------------------------ pools & render
    def _init_pools(self) -> None:
        self._qat_header = tk.Label(
            self.qat_bar, text="Quick Access:", font=("Segoe UI", 8), bg="#f1f5f9", fg=C_TEXT_MUTED
        )
        self._qat_header.pack(side="left", padx=(0, 4))
        self._qat_pool = _SlotPool(self._make_qat_slot)

        self._file_tab_lbl = tk.Label(
            self.preview_tab_strip,
            text="  File  ",
            font=("Segoe UI", 9),
            bg=C_SUCCESS,
            fg="#ffffff",
            padx=6,
            pady=3,
        )
        self._file_tab_lbl.pack(side="left")
        self._tab_pool = _SlotPool(self._make_tab_slot)

        self._msg_label = tk.Label(
            self.preview_band, text="", font=("Segoe UI", 9), bg=_BG, fg=C_TEXT_MUTED
        )
        self._group_pool = _SlotPool(self._make_group_slot)
        self._badge_pool = _SlotPool(self._make_badge_slot)

    def _bind_slot_events(self, widgets, state: dict, on_click=None) -> None:
        tip = self._tooltip
        for w in widgets:
            w.bind(
                "<Enter>",
                lambda e, s=state: tip.schedule(s["tip"], x=e.x_root, y=e.y_root) if s["tip"] else None,
                add="+",
            )
            w.bind("<Leave>", lambda _e: tip.hide(), add="+")
            w.bind("<ButtonPress>", lambda _e: tip.hide(), add="+")
            w.bind(
                "<Button-1>",
                on_click if on_click is not None else (
                    lambda _e, s=state: self.on_select_key(s["tag"], s["key"]) if s["key"] else None
                ),
                add="+",
            )

    @staticmethod
    def _set_slot_meta(slot: dict, widgets, tag: str, key: str, tip: str) -> None:
        slot["tag"] = tag
        slot["key"] = key
        slot["tip"] = tip
        cursor = "hand2" if key else ""
        if slot.get("cursor") != cursor:
            slot["cursor"] = cursor
            for w in widgets:
                w.configure(cursor=cursor)

    def _make_qat_slot(self) -> dict:
        lbl = tk.Label(self.qat_bar, bg="#f1f5f9", padx=2)
        slot = {"lbl": lbl, "tag": "", "key": "", "tip": "", "cursor": "", "hide": lbl.pack_forget}
        self._bind_slot_events([lbl], slot)
        return slot

    def _make_tab_slot(self) -> dict:
        lbl = tk.Label(self.preview_tab_strip, padx=6, pady=3, cursor="hand2")
        slot = {"lbl": lbl, "tab": None, "hide": lbl.pack_forget}
        lbl.bind("<Button-1>", lambda _e, s=slot: self._on_tab_click(s["tab"]) if s["tab"] else None)
        return slot

    def _make_badge_slot(self) -> dict:
        lbl = tk.Label(
            self.badges,
            font=("Segoe UI", 8),
            bg="#ffffff",
            highlightbackground="#cbd5e1",
            highlightthickness=1,
            padx=6,
            pady=1,
        )
        return {"lbl": lbl, "hide": lbl.pack_forget}

    def _make_group_slot(self) -> dict:
        box = tk.Frame(
            self.preview_band, bg=_BG, highlightbackground="#e2e8f0", highlightthickness=1, padx=4
        )
        content = tk.Frame(box, bg=_BG)
        content.pack(side="top", fill="both", expand=True)
        spacer = tk.Frame(content, bg=_BG, width=1, height=BAND_H)
        spacer.pack(side="left")

        label_row = tk.Frame(box, bg=_BG)
        label_row.pack(side="bottom", fill="x")
        lbl = tk.Label(label_row, font=("Segoe UI", 8), bg=_BG, fg=C_TEXT_MUTED)
        lbl.pack(side="left", expand=True)

        note = tk.Label(
            content, text="built-in", font=("Segoe UI", 8, "italic"), bg=_BUILTIN_BG, fg=_DISABLED_FG
        )
        launcher = tk.Label(label_row, text="↘", font=("Segoe UI", 8), bg=_BG, fg=C_TEXT_MUTED)
        launcher_state = {"tag": "dialogBoxLauncher", "key": "", "tip": "", "cursor": ""}
        self._bind_slot_events([launcher], launcher_state)

        slot = {
            "box": box,
            "content": content,
            "spacer": spacer,
            "label_row": label_row,
            "lbl": lbl,
            "note": note,
            "launcher": launcher,
            "launcher_state": launcher_state,
            "tag": "group",
            "key": "",
            "tip": "",
            "cursor": "",
            "col_pool": _SlotPool(lambda c=content: self._make_col_slot(c)),
            "hide": box.pack_forget,
        }
        self._bind_slot_events([box, content, lbl, label_row], slot)
        return slot

    def _make_col_slot(self, content: tk.Frame) -> dict:
        sep = tk.Frame(content, bg="#cbd5e1", width=1)
        sep_state = {"tag": "separator", "key": "", "tip": "", "cursor": ""}
        self._bind_slot_events([sep], sep_state)

        col = tk.Frame(content, bg=_BG)
        large_img = tk.Label(col, bg=_BG)
        large_lbl = tk.Label(col, bg=_BG, wraplength=LARGE_LABEL_WRAP, justify="center")
        large_state = {"tag": "", "key": "", "tip": "", "cursor": ""}
        self._bind_slot_events([col, large_img, large_lbl], large_state)

        rows = [self._make_row_slot(col) for _ in range(3)]
        return {
            "sep": sep,
            "sep_state": sep_state,
            "col": col,
            "large_img": large_img,
            "large_lbl": large_lbl,
            "large_state": large_state,
            "rows": rows,
            "hide": lambda: (sep.pack_forget(), col.pack_forget()),
        }

    def _make_row_slot(self, col: tk.Frame) -> dict:
        row_frame = tk.Frame(col, bg=_BG, height=ROW_H)
        joined = tk.Frame(row_frame, bg=_BG, highlightbackground="#cbd5e1", highlightthickness=1)
        return {
            "row_frame": row_frame,
            "joined": joined,
            "normal_pool": _SlotPool(lambda p=row_frame: self._make_ctrl_slot(p)),
            "joined_pool": _SlotPool(lambda p=joined: self._make_ctrl_slot(p)),
            "hide": row_frame.pack_forget,
        }

    def _make_ctrl_slot(self, parent: tk.Frame) -> dict:
        frame = tk.Frame(parent, bg=_BG)
        img = tk.Label(frame, bg=_BG)
        lbl = tk.Label(frame, bg=_BG)
        field_box = tk.Frame(frame, bg=_BG, highlightbackground=C_BORDER, highlightthickness=1, height=18)
        field_box.pack_propagate(False)
        field_lbl = tk.Label(field_box, font=("Segoe UI", 9), anchor="w")
        field_arrow = tk.Label(field_box, text="▾", font=("Segoe UI", 8), fg=C_TEXT_MUTED)
        slot = {
            "frame": frame,
            "img": img,
            "lbl": lbl,
            "field_box": field_box,
            "field_lbl": field_lbl,
            "field_arrow": field_arrow,
            "tag": "",
            "key": "",
            "tip": "",
            "cursor": "",
            "hide": frame.pack_forget,
        }
        self._bind_slot_events([frame, img, lbl, field_box], slot)
        return slot

    def _render(self, ribbon: PvRibbon) -> None:
        self._tooltip.hide()
        set_window_redraw(self.preview_card, False)
        try:
            self._render_qat(ribbon)
            tabs = ribbon.tabs
            custom_tabs = [t for t in tabs if not t.builtin]
            custom_groups = [g for t in tabs for g in t.groups if not g.builtin]
            n_ctrls = sum(
                len(row.items) for g in custom_groups for col in g.columns for row in col.rows
            )
            self.lbl_summary.config(
                text=f"{self._host_label} · {len(custom_tabs)} custom tab(s) · "
                f"{len(custom_groups)} custom group(s) · {n_ctrls} control(s)"
            )

            active = next((t for t in tabs if t.key == self._active_tab_key), None)
            if active is None:
                active = custom_tabs[0] if custom_tabs else (tabs[0] if tabs else None)
            self._active_tab_key = active.key if active else ""

            self._render_tab_strip(ribbon, active)

            self._group_pool.reset()
            if active is None:
                self._message(
                    "No visible tab: the XML Editor is empty, has no <tab>, or startFromScratch hides "
                    "every built-in tab. New Tab (right-click the file row) starts a design."
                )
            elif not active.groups:
                self._message("This tab has no visible group.")
            else:
                self._msg_label.pack_forget()
                prev_box = None
                for group in active.groups:
                    prev_box = self._render_group(group, prev_box)
            self._group_pool.hide_unused()

            self._render_badges(ribbon)
            self.preview_band.update_idletasks()
            self._sync_scroll()
        finally:
            set_window_redraw(self.preview_card, True)

    def _message(self, text: str) -> None:
        self._msg_label.configure(text=text)
        self._msg_label.pack(pady=24, padx=8)

    def _render_qat(self, ribbon: PvRibbon) -> None:
        self._qat_pool.reset()
        if not ribbon.qat:
            self._qat_pool.hide_unused()
            self.qat_bar.pack_forget()
            return
        self.qat_bar.pack(fill="x", pady=(0, 4), before=self.preview_tab_strip)
        prev: tk.Widget = self._qat_header
        for ctrl in ribbon.qat:
            slot = self._qat_pool.acquire()
            photo = self._icon(ctrl, 16) or self.ui_icons["button"]
            lbl = slot["lbl"]
            lbl.configure(image=photo)
            self._set_slot_meta(slot, [lbl], ctrl.tag, ctrl.key, self._control_tip(ctrl))
            prev = _pack_ordered(lbl, prev, self.qat_bar, side="left")
        self._qat_pool.hide_unused()

    def _render_tab_strip(self, ribbon: PvRibbon, active: PvTab | None) -> None:
        self._tab_pool.reset()
        prev: tk.Widget = self._file_tab_lbl
        for tab in ribbon.tabs:
            slot = self._tab_pool.acquire()
            is_active = tab is active
            if tab.contextual_set:
                fg = C_WARNING
            elif tab.builtin:
                fg = C_TEXT_MUTED
            else:
                fg = C_ACCENT if is_active else C_TEXT_PRIMARY
            text = _display_label(tab) or tab.key
            slot["tab"] = tab
            lbl = slot["lbl"]
            lbl.configure(
                text=f"  {text}  ",
                font=("Segoe UI", 9, "bold" if is_active else "normal"),
                bg=_BG if is_active else "#e2e8f0",
                fg=fg,
            )
            prev = _pack_ordered(lbl, prev, self.preview_tab_strip, side="left", padx=(2, 0))
        self._tab_pool.hide_unused()

    def _on_tab_click(self, tab: PvTab) -> None:
        self._active_tab_key = tab.key
        if not tab.builtin:
            self.on_select_key("tab", tab.key)
        if self._shown is not None:
            self._render(self._shown)

    def _render_group(self, group: PvGroup, prev_box: tk.Widget | None) -> tk.Widget:
        slot = self._group_pool.acquire()
        bg = _BUILTIN_BG if group.builtin else _BG
        box = slot["box"]
        content = slot["content"]
        label_row = slot["label_row"]
        lbl = slot["lbl"]

        box.configure(bg=bg)
        content.configure(bg=bg)
        slot["spacer"].configure(bg=bg)
        label_row.configure(bg=bg)

        title = _display_label(group) or ("" if group.builtin else group.key)
        lbl.configure(
            text=title,
            font=("Segoe UI", 8, "italic" if group.label_dynamic else "normal"),
            bg=bg,
        )

        col_pool: _SlotPool = slot["col_pool"]
        col_pool.reset()

        if group.builtin:
            slot["launcher"].pack_forget()
            slot["note"].pack(side="left", padx=10, after=slot["spacer"])
            self._set_slot_meta(slot, [box, content, lbl, label_row], "group", "", "")
            col_pool.hide_unused()
            return _pack_ordered(box, prev_box, self.preview_band, side="left", fill="y", padx=(0, 4))

        slot["note"].pack_forget()
        if group.launcher is not None:
            slot["launcher"].configure(bg=bg)
            slot["launcher"].pack(side="right")
            self._set_slot_meta(
                slot["launcher_state"],
                [slot["launcher"]],
                "dialogBoxLauncher",
                group.launcher.key or group.key,
                self._control_tip(group.launcher),
            )
        else:
            slot["launcher"].pack_forget()

        prev_col: tk.Widget = slot["spacer"]
        for column in group.columns:
            prev_col = self._render_column(col_pool, content, column, prev_col)
        col_pool.hide_unused()

        self._set_slot_meta(
            slot, [box, content, lbl, label_row], "group", group.key, f"Group '{title}'\nid: {group.key}"
        )
        return _pack_ordered(box, prev_box, self.preview_band, side="left", fill="y", padx=(0, 4))

    def _render_column(
        self, col_pool: _SlotPool, content: tk.Frame, column: PvColumn, prev_col: tk.Widget
    ) -> tk.Widget:
        slot = col_pool.acquire()
        if column.kind == "separator":
            slot["col"].pack_forget()
            sep = slot["sep"]
            if column.key:
                self._set_slot_meta(slot["sep_state"], [sep], "separator", column.key, "separator")
            else:
                self._set_slot_meta(slot["sep_state"], [sep], "separator", "", "")
            return _pack_ordered(sep, prev_col, content, side="left", fill="y", padx=4, pady=2)

        slot["sep"].pack_forget()
        col = slot["col"]
        if column.kind == "large":
            for row_slot in slot["rows"]:
                row_slot["hide"]()
            self._render_large(slot, column.rows[0].items[0])
            return _pack_ordered(col, prev_col, content, side="left", fill="y", padx=2, anchor="n")

        slot["large_img"].pack_forget()
        slot["large_lbl"].pack_forget()
        self._set_slot_meta(slot["large_state"], [col], "", "", "")

        prev_row: tk.Widget | None = None
        for idx, row_slot in enumerate(slot["rows"]):
            if idx < len(column.rows):
                self._render_row(row_slot, column.rows[idx])
                prev_row = _pack_ordered(
                    row_slot["row_frame"], prev_row, col, side="top", anchor="w", fill="x"
                )
            else:
                row_slot["hide"]()
        return _pack_ordered(col, prev_col, content, side="left", fill="y", padx=2, anchor="n")

    def _render_row(self, row_slot: dict, row: PvRow) -> None:
        normal_pool: _SlotPool = row_slot["normal_pool"]
        joined_pool: _SlotPool = row_slot["joined_pool"]
        normal_pool.reset()
        joined_pool.reset()

        if row.kind == "buttonGroup":
            normal_pool.hide_unused()
            row_slot["joined"].pack(side="left", pady=1)
            prev_ctrl: tk.Widget | None = None
            for item in row.items:
                prev_ctrl = self._render_normal(joined_pool, row_slot["joined"], item, pad=0, prev=prev_ctrl)
            joined_pool.hide_unused()
            return

        joined_pool.hide_unused()
        row_slot["joined"].pack_forget()
        prev_ctrl = None
        for item in row.items:
            prev_ctrl = self._render_normal(normal_pool, row_slot["row_frame"], item, prev=prev_ctrl)
        normal_pool.hide_unused()

    # ------------------------------------------------------------------ controls
    def _render_large(self, col_slot: dict, ctrl: PvControl) -> None:
        fg = C_TEXT_PRIMARY if ctrl.enabled else _DISABLED_FG
        widgets = [col_slot["col"]]
        img = col_slot["large_img"]
        lbl = col_slot["large_lbl"]

        photo = (self._icon(ctrl, 32) or self._type_icon(ctrl, 32)) if ctrl.show_image else None
        if photo is not None:
            img.configure(image=photo)
            img.pack(side="top", pady=(2, 1))
            widgets.append(img)
        else:
            img.pack_forget()

        text = _display_label(ctrl)
        if ctrl.tag in _MENU_LIKE:
            text = f"{text} ▾" if text else "▾"
        if ctrl.show_label and text:
            lbl.configure(
                text=text,
                font=("Segoe UI", 9, "italic" if ctrl.label_dynamic else "normal"),
                fg=fg,
            )
            lbl.pack(side="top", after=img if photo is not None else None)
            widgets.append(lbl)
        else:
            lbl.pack_forget()

        self._set_slot_meta(col_slot["large_state"], widgets, ctrl.tag, ctrl.key, self._control_tip(ctrl))

    def _render_normal(
        self, pool: _SlotPool, parent: tk.Frame, ctrl: PvControl, pad: int = 2, prev: tk.Widget | None = None
    ) -> tk.Widget:
        slot = pool.acquire()
        fg = C_TEXT_PRIMARY if ctrl.enabled else _DISABLED_FG
        frame = slot["frame"]
        img = slot["img"]
        lbl = slot["lbl"]
        field_box = slot["field_box"]
        field_lbl = slot["field_lbl"]
        field_arrow = slot["field_arrow"]

        widgets: list[tk.Widget] = [frame]
        font = ("Segoe UI", 9, "italic" if ctrl.label_dynamic else "normal")
        text = _display_label(ctrl)

        photo = None
        if ctrl.tag == "checkBox":
            photo = self.ui_icons["check_off"]
        elif ctrl.show_image:
            photo = self._icon(ctrl, 16)
        if photo is not None:
            img.configure(image=photo)
            prev_inner: tk.Widget | None = _pack_ordered(img, None, frame, side="left")
            widgets.append(img)
        else:
            img.pack_forget()
            prev_inner = None

        if ctrl.tag in ("dropDown", "comboBox", "editBox"):
            if ctrl.show_label and text:
                lbl.configure(text=text, font=font, fg=fg)
                prev_inner = _pack_ordered(lbl, prev_inner, frame, side="left", padx=(2, 4))
                widgets.append(lbl)
            else:
                lbl.pack_forget()

            width = self._font.measure(ctrl.attrs.get("sizeString") or DEFAULT_SIZE_STRING)
            box_bg = _BG if ctrl.tag != "editBox" else "#f8fafc"
            field_box.configure(bg=box_bg, width=width + 18)
            shown = ""
            if ctrl.tag == "dropDown" and ctrl.children:
                shown = _display_label(ctrl.children[0])
            field_lbl.configure(text=shown, bg=box_bg, fg=fg)
            field_lbl.pack(side="left", fill="x", expand=True, padx=2)
            if ctrl.tag != "editBox":
                field_arrow.configure(bg=box_bg)
                field_arrow.pack(side="right")
            else:
                field_arrow.pack_forget()
            _pack_ordered(field_box, prev_inner, frame, side="left")
            widgets.append(field_box)
        else:
            field_box.pack_forget()
            if ctrl.tag in _MENU_LIKE:
                text = f"{text} ▾" if text else "▾"
            if (ctrl.show_label or photo is None) and text:
                lbl.configure(text=text, font=font, fg=fg)
                _pack_ordered(lbl, prev_inner, frame, side="left", padx=(2, 0))
                widgets.append(lbl)
            else:
                lbl.pack_forget()

        self._set_slot_meta(slot, widgets, ctrl.tag, ctrl.key, self._control_tip(ctrl))
        return _pack_ordered(frame, prev, parent, side="left", padx=pad, pady=1)

    def _render_badges(self, ribbon: PvRibbon) -> None:
        self._badge_pool.reset()
        chips: list[tuple[str, str]] = []
        if ribbon.start_from_scratch:
            chips.append(("startFromScratch: built-in tabs hidden", C_WARNING))
        for id_mso, action in ribbon.commands:
            chips.append((f"<command idMso=\"{id_mso}\"> → {action or 'repurposed'}", C_ACCENT))
        if ribbon.has_backstage:
            chips.append(("<backstage> customized (File tab)", C_ACCENT))
        for note in ribbon.notes:
            chips.append((note, C_WARNING))
        prev: tk.Widget | None = None
        for text, color in chips:
            slot = self._badge_pool.acquire()
            lbl = slot["lbl"]
            lbl.configure(text=text, fg=color)
            prev = _pack_ordered(lbl, prev, self.badges, side="left", padx=(0, 4))
        self._badge_pool.hide_unused()

    # ------------------------------------------------------------------ helpers

    @staticmethod
    def _control_tip(ctrl: PvControl) -> str:
        lines = [f"<{ctrl.tag}> {_display_label(ctrl) or ''}".rstrip()]
        if ctrl.key:
            lines.append(f"{'idMso' if ctrl.builtin else 'id'}: {ctrl.key}")
        for attr in ("onAction", "onChange", "getPressed", "screentip", "supertip", "keytip"):
            if ctrl.attrs.get(attr):
                lines.append(f"{attr}: {ctrl.attrs[attr]}")
        if ctrl.image:
            kind, name = ctrl.image
            lines.append(
                {"custom": f"image: {name} (custom PNG)", "mso": f"imageMso: {name} (generic icon)",
                 "dynamic": f"getImage: {name}"}[kind]
            )
        if not ctrl.enabled:
            lines.append("enabled: false")
        return "\n".join(lines)

    def _type_icon(self, ctrl: PvControl, size: int):
        key = _TYPE_ICON.get(ctrl.tag)
        return self._vault_photo(key, size, ctrl.enabled) if key else None

    def _icon(self, ctrl: PvControl, size: int):
        """Icon for a control at `size` px, or None when Office would draw none."""
        if ctrl.image is None:
            return None
        kind, name = ctrl.image
        if kind == "custom":
            photo = self._custom_photo(name, size, ctrl.enabled)
            return photo if photo is not None else self._type_icon(ctrl, size)
        if kind == "mso":
            key = _mso_icon_key(name)
            if key:
                return self._vault_photo(key, size, ctrl.enabled)
        return self._type_icon(ctrl, size) or self._vault_photo("button", size, ctrl.enabled)

    def _vault_photo(self, key: str, size: int, enabled: bool = True):
        cache_key = ("vault", key, size, enabled)
        if cache_key not in self._photo_cache:
            img = UIIconVault.get_images(size).get(key)
            if img is None:
                return None
            self._photo_cache[cache_key] = ImageTk.PhotoImage(_faded(img) if not enabled else img)
        return self._photo_cache[cache_key]

    def _custom_photo(self, icon_id: str, size: int, enabled: bool):
        data = self._custom_images.get(icon_id)
        if not data:
            return None
        cache_key = ("custom", icon_id, size, enabled, hash(data))
        if cache_key not in self._photo_cache:
            try:
                img = Image.open(io.BytesIO(data)).convert("RGBA")
            except Exception:
                return None
            img = img.resize((size, size), Image.Resampling.LANCZOS)
            self._photo_cache[cache_key] = ImageTk.PhotoImage(_faded(img) if not enabled else img)
        return self._photo_cache[cache_key]


def _faded(img: Image.Image) -> Image.Image:
    """Disabled look: same icon at 40% opacity."""
    faded = img.copy()
    faded.putalpha(faded.getchannel("A").point(lambda a: int(a * 0.4)))
    return faded
