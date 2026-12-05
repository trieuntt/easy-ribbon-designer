"""
Interactive Full-Width Top Ribbon Canvas (`LivePreviewPane`): permanently docked WYSIWYG
Office Ribbon designer surface with click-to-select, active selection outline, inline
ghost `+ Tab` / `+ Add Group` / `+ Control` actions, Smart Onboarding cards, and No-Document Hero.
"""

from collections.abc import Callable
import io
import os
import tkinter as tk
from tkinter import font as tkfont, ttk

from PIL import Image, ImageTk

from ..config import (
    C_ACCENT,
    C_BG_CARD,
    C_BORDER,
    C_CHIP_BG,
    C_CHIP_HOVER,
    C_DANGER,
    C_ERROR_BG,
    C_RADIO_SELECTED_BG,
    C_SUCCESS,
    C_SURFACE_MUTED,
    C_SURFACE_SUBTLE,
    C_TEXT_DISABLED,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_WARNING,
    C_WARNING_BG,
    FONT_UI_BODY,
    FONT_UI_BODY_BOLD,
    FONT_UI_CAPTION,
    FONT_UI_CAPTION_BOLD,
)
from ..constants import STARTER_TEMPLATES
from ..core.ribbon_preview import PvColumn, PvControl, PvGroup, PvRibbon, PvRow, PvTab
from .icons import UIIconVault
from .tooltip import NativeTooltip
from .widgets import create_studio_button, set_window_redraw

_UNSET = object()

ROW_H = 22  # one normal-size control row; Office stacks 3 rows per column
BAND_H = ROW_H * 3 + 8
CANVAS_BAND_HEIGHT = BAND_H + 34
LARGE_LABEL_WRAP = 68
DEFAULT_SIZE_STRING = "WWWWWWWWWW"
_BG = C_BG_CARD
_BUILTIN_BG = C_SURFACE_MUTED
_DISABLED_FG = C_TEXT_DISABLED
_MENU_LIKE = ("menu", "splitButton", "gallery", "dynamicMenu")
_HOST_FILE_TAB_COLORS = {
    "Excel": "#15803d",
    "Word": "#0369a1",
    "PowerPoint": "#c2410c",
}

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


def _pack_ordered(widget: tk.Widget, prev: tk.Widget | None, parent: tk.Misc, **opts) -> tk.Widget:
    if prev is not None:
        opts["after"] = prev
    else:
        packed = parent.pack_slaves()
        if packed and packed[0] is not widget:
            opts["before"] = packed[0]
    widget.pack(**opts)
    return widget


class _SlotPool:
    """Reuses a stable set of Tk widget dicts across renders (zero widget churn)."""

    def __init__(self, factory: Callable[[], dict]):
        self._factory = factory
        self._slots: list[dict] = []
        self._used = 0

    def reset(self) -> None:
        self._used = 0

    def acquire(self) -> dict:
        if self._used == len(self._slots):
            self._slots.append(self._factory())
        slot = self._slots[self._used]
        self._used += 1
        return slot

    def hide_unused(self) -> None:
        for slot in self._slots[self._used :]:
            slot["hide"]()
        self._used = 0


class LivePreviewPane(tk.Frame):
    """Docked interactive full-width Office Ribbon Canvas with Hero, Onboarding, and WYSIWYG Ribbon views."""

    def __init__(
        self,
        master,
        ui_icons: dict,
        on_select_key: Callable[[str, str], None],
        *,
        on_open_file: Callable[[], None] | None = None,
        on_open_recent: Callable[[str], None] | None = None,
        on_add_tab: Callable[[], None] | None = None,
        on_add_builtin_group: Callable[[], None] | None = None,
        on_add_group: Callable[[str], None] | None = None,
        on_add_control: Callable[[str], None] | None = None,
        on_apply_template: Callable[[str], None] | None = None,
    ):
        super().__init__(
            master,
            bg=C_BG_CARD,
            highlightbackground=C_BORDER,
            highlightthickness=1,
        )
        self.ui_icons = ui_icons
        self.on_select_key = on_select_key
        self._on_open_file = on_open_file
        self._on_open_recent = on_open_recent
        self._on_add_tab = on_add_tab
        self._on_add_builtin_group = on_add_builtin_group
        self._on_add_group = on_add_group
        self._on_add_control = on_add_control
        self._on_apply_template = on_apply_template

        self._shown: PvRibbon | None = None
        self._custom_images: dict[str, bytes] = {}
        self._host_label = "Excel"
        self._active_tab_key: str = ""
        self._selected_key: str | None = None
        self._preserved_tags: list[str] = []
        self._view_mode: str = "hero"
        self._photo_cache: dict[tuple, ImageTk.PhotoImage] = {}
        self._slot_highlights: dict[str, list[tuple[tk.Frame, str, str]]] = {}
        self._font = tkfont.Font(family="Segoe UI", size=9)
        self._tooltip = NativeTooltip(self)

        self._build()
        self._init_pools()
        self.bind("<Destroy>", self._on_destroy, add="+")

    # ------------------------------------------------------------------ lifecycle
    def _on_destroy(self, event=None) -> None:
        if event is not None and event.widget is not self:
            return
        self._tooltip.hide()

    # ------------------------------------------------------------------ state accessors
    def current_view_mode(self) -> str:
        return self._view_mode

    def selected_key(self) -> str | None:
        return self._selected_key

    def preserved_badge_text(self) -> str:
        return str(self._preserved_pill.cget("text")) if self._preserved_pill.winfo_manager() else ""

    def trigger_onboarding_action(self, action_key: str) -> None:
        if action_key == "new_tab" and self._on_add_tab:
            self._on_add_tab()
        elif action_key == "builtin_group" and self._on_add_builtin_group:
            self._on_add_builtin_group()
        elif action_key == "template" and self._on_apply_template:
            first_key = next(iter(STARTER_TEMPLATES.keys()), "business_tools")
            self._on_apply_template(first_key)

    def trigger_inline_add_tab(self) -> None:
        if self._on_add_tab:
            self._on_add_tab()

    def trigger_inline_add_group(self, tab_key: str | None = None) -> None:
        if self._on_add_group:
            self._on_add_group(tab_key or self._active_tab_key)

    def trigger_inline_add_control(self, group_key: str) -> None:
        if self._on_add_control:
            self._on_add_control(group_key)

    # ------------------------------------------------------------------ build UI
    def _build(self) -> None:
        # Container with comfortable fixed height so ribbon + scrollbar never clip or crush.
        self._base_stage_height = CANVAS_BAND_HEIGHT + 72
        self._stage = tk.Frame(self, bg=C_BG_CARD, height=self._base_stage_height)
        self._stage.pack(fill="both", expand=True)
        self._stage.pack_propagate(False)

        self._build_hero_view()
        self._build_onboarding_view()
        self._build_ribbon_view()
        self._show_view("hero")

    def _build_hero_view(self) -> None:
        self._hero_frame = tk.Frame(self._stage, bg=C_SURFACE_SUBTLE, padx=20, pady=14)

        inner = tk.Frame(self._hero_frame, bg=C_SURFACE_SUBTLE)
        inner.place(relx=0.5, rely=0.5, anchor="center")

        top = tk.Frame(inner, bg=C_SURFACE_SUBTLE)
        top.pack(side="top")
        tk.Label(
            top,
            image=self.ui_icons.get("office_excel", ""),
            bg=C_SURFACE_SUBTLE,
        ).pack(side="left", padx=(0, 8))
        tk.Label(
            top,
            text="Visual Office Ribbon Designer",
            font=("Segoe UI", 12, "bold"),
            bg=C_SURFACE_SUBTLE,
            fg=C_TEXT_PRIMARY,
        ).pack(side="left")

        tk.Label(
            inner,
            text="Open an Excel, Word, or PowerPoint file to design its Custom Ribbon visually — no XML coding needed.",
            font=FONT_UI_BODY,
            bg=C_SURFACE_SUBTLE,
            fg=C_TEXT_MUTED,
        ).pack(side="top", pady=(4, 10))

        action_row = tk.Frame(inner, bg=C_SURFACE_SUBTLE)
        action_row.pack(side="top")
        self._hero_open_btn = create_studio_button(
            action_row,
            "Open Office File...",
            lambda: self._on_open_file() if self._on_open_file else None,
            primary=True,
            icon=self.ui_icons.get("open_file"),
        )
        self._hero_open_btn.pack(side="left", padx=(0, 8))

        self._hero_recents_row = tk.Frame(action_row, bg=C_SURFACE_SUBTLE)
        self._hero_recents_row.pack(side="left")

    def _build_onboarding_view(self) -> None:
        self._onboarding_frame = tk.Frame(self._stage, bg=C_SURFACE_SUBTLE, padx=16, pady=10)

        hdr = tk.Frame(self._onboarding_frame, bg=C_SURFACE_SUBTLE)
        hdr.pack(side="top", fill="x", pady=(0, 8))
        self._onboarding_title = tk.Label(
            hdr,
            text="This document has no Custom Ribbon yet — pick a quick way to start:",
            font=FONT_UI_BODY_BOLD,
            bg=C_SURFACE_SUBTLE,
            fg=C_TEXT_PRIMARY,
            anchor="w",
        )
        self._onboarding_title.pack(side="left")

        cards = tk.Frame(self._onboarding_frame, bg=C_SURFACE_SUBTLE)
        cards.pack(side="top", fill="both", expand=True)

        self._onboarding_icons = UIIconVault.get_photos(24, master=self)
        card_specs = (
            (
                "new_tab",
                "add_tab",
                "New Custom Tab",
                "Create a dedicated tab with your own groups and buttons",
                "Create Tab →",
            ),
            (
                "builtin_group",
                "tab_builtin",
                "Add to Built-in Tab",
                "Place a custom group directly inside Home or another built-in tab",
                "Add Group →",
            ),
            (
                "template",
                "star",
                "Starter Template",
                "Start from a ready-made Ribbon layout and customize labels & macros",
                "Apply Template →",
            ),
        )
        for idx, (action_key, icon_key, title, desc, cta_text) in enumerate(card_specs):
            card = tk.Frame(
                cards,
                bg=C_BG_CARD,
                highlightbackground=C_BORDER,
                highlightthickness=1,
                padx=14,
                pady=12,
                cursor="hand2",
            )
            card.grid(row=0, column=idx, sticky="nsew", padx=(0 if idx == 0 else 10, 0))
            cards.columnconfigure(idx, weight=1)

            row_top = tk.Frame(card, bg=C_BG_CARD, cursor="hand2")
            row_top.pack(fill="x")
            ico = tk.Label(
                row_top,
                image=self._onboarding_icons.get(icon_key, self.ui_icons.get(icon_key, "")),
                bg=C_BG_CARD,
                cursor="hand2",
            )
            ico.pack(side="left", padx=(0, 8))
            lbl_t = tk.Label(
                row_top, text=title, font=("Segoe UI", 10, "bold"), bg=C_BG_CARD, fg=C_TEXT_PRIMARY, cursor="hand2"
            )
            lbl_t.pack(side="left")
            lbl_d = tk.Label(
                card,
                text=desc,
                font=FONT_UI_BODY,
                bg=C_BG_CARD,
                fg=C_TEXT_MUTED,
                anchor="w",
                justify="left",
                wraplength=280,
                cursor="hand2",
            )
            lbl_d.pack(fill="x", pady=(6, 8))
            lbl_cta = tk.Label(
                card,
                text=cta_text,
                font=FONT_UI_CAPTION_BOLD,
                bg=C_BG_CARD,
                fg=C_ACCENT,
                anchor="w",
                cursor="hand2",
            )
            lbl_cta.pack(fill="x")

            widgets = (card, row_top, ico, lbl_t, lbl_d, lbl_cta)

            def _enter(_e, c=card, ws=widgets):
                c.configure(highlightbackground=C_ACCENT, bg=C_RADIO_SELECTED_BG)
                for w in ws[1:]:
                    w.configure(bg=C_RADIO_SELECTED_BG)

            def _leave(_e, c=card, ws=widgets):
                c.configure(highlightbackground=C_BORDER, bg=C_BG_CARD)
                for w in ws[1:]:
                    w.configure(bg=C_BG_CARD)

            def _click(_e, ak=action_key):
                self.trigger_onboarding_action(ak)

            for w in widgets:
                w.bind("<Enter>", _enter, add="+")
                w.bind("<Leave>", _leave, add="+")
                w.bind("<Button-1>", _click, add="+")

        cards.rowconfigure(0, weight=1)

    def _build_ribbon_view(self) -> None:
        self._ribbon_frame = tk.Frame(self._stage, bg=C_SURFACE_SUBTLE, padx=8, pady=6)

        self.banner = tk.Label(
            self._ribbon_frame,
            text="",
            font=FONT_UI_BODY,
            bg=C_ERROR_BG,
            fg=C_DANGER,
            anchor="w",
            padx=8,
            pady=3,
        )

        self.qat_bar = tk.Frame(self._ribbon_frame, bg=C_SURFACE_SUBTLE)

        # Tab strip: [File] [Home] [Insert] [Custom Tab] [+ Tab]  ... [Preserved] [Summary]
        self.preview_tab_strip = tk.Frame(self._ribbon_frame, bg=C_CHIP_BG, height=28)
        self.preview_tab_strip.pack(fill="x")

        self._tab_right = tk.Frame(self.preview_tab_strip, bg=C_CHIP_BG)
        self._tab_right.pack(side="right", padx=(6, 4))

        self._preserved_pill = tk.Label(
            self._tab_right,
            text="",
            font=FONT_UI_CAPTION_BOLD,
            bg=C_WARNING_BG,
            fg=C_WARNING,
            highlightbackground=C_WARNING,
            highlightthickness=1,
            padx=6,
            pady=1,
            cursor="arrow",
        )
        self._preserved_pill.bind(
            "<Enter>",
            lambda _e: self._tooltip.schedule(
                "Preserved RibbonX blocks",
                detail="Kept losslessly on Save. Use File > XML Exchange to export.",
                anchor=self._preserved_pill,
            ),
            add="+",
        )
        self._preserved_pill.bind("<Leave>", lambda _e: self._tooltip.hide(), add="+")

        band_outer = tk.Frame(
            self._ribbon_frame,
            bg=_BG,
            highlightbackground=C_CHIP_HOVER,
            highlightthickness=1,
        )
        band_outer.pack(fill="both", expand=True, pady=(2, 0))

        self.preview_canvas = tk.Canvas(
            band_outer,
            bg=_BG,
            bd=0,
            highlightthickness=0,
            height=CANVAS_BAND_HEIGHT,
        )
        self._sb_x = ttk.Scrollbar(
            band_outer,
            orient="horizontal",
            command=self.preview_canvas.xview,
            style="Horizontal.TScrollbar",
        )
        self.preview_canvas.configure(xscrollcommand=self._sb_x.set)
        # Pack canvas; horizontal scrollbar is auto-shown ONLY when band overflows canvas width.
        self.preview_canvas.pack(side="top", fill="both", expand=True)

        self.preview_band = tk.Frame(self.preview_canvas, bg=_BG, padx=8, pady=6)
        self.preview_canvas.create_window((0, 0), window=self.preview_band, anchor="nw")
        self.preview_band.bind("<Configure>", self._sync_scroll)
        self.preview_canvas.bind("<Configure>", self._sync_scroll)

    def _show_view(self, mode: str) -> None:
        self._view_mode = mode
        for key, frame in (
            ("hero", self._hero_frame),
            ("onboarding", self._onboarding_frame),
            ("ribbon", self._ribbon_frame),
        ):
            if key == mode:
                if not frame.winfo_manager():
                    frame.pack(fill="both", expand=True)
            else:
                if frame.winfo_manager():
                    frame.pack_forget()

    def _sync_scroll(self, _event=None) -> None:
        self.preview_canvas.configure(scrollregion=self.preview_canvas.bbox("all"))
        req_w = self.preview_band.winfo_reqwidth()
        vis_w = self.preview_canvas.winfo_width()
        needs_scroll = vis_w > 1 and req_w > vis_w + 4
        if needs_scroll:
            if not self._sb_x.winfo_manager():
                self._sb_x.pack(side="bottom", fill="x", before=self.preview_canvas)
        else:
            if self._sb_x.winfo_manager():
                self._sb_x.pack_forget()
            self.preview_canvas.xview_moveto(0.0)

    # ------------------------------------------------------------------ public API
    def update_preview(
        self,
        ribbon: PvRibbon,
        custom_images: dict[str, bytes],
        host_label: str = "Excel",
        *,
        has_document: bool = True,
        selected_key: str | None | object = _UNSET,
        preserved_tags: list[str] | None = None,
        recent_files: list[str] | None = None,
    ) -> None:
        """Render Hero, Onboarding, or active Interactive Ribbon Canvas."""
        self._custom_images = custom_images or {}
        self._evict_stale_custom_photos()
        self._host_label = host_label or "Excel"
        self._preserved_tags = list(preserved_tags or ())
        if selected_key is not _UNSET:
            self._selected_key = selected_key  # type: ignore[assignment]

        if not has_document:
            self._shown = None
            self._populate_hero_recents(recent_files or [])
            self._show_view("hero")
            return

        has_custom_content = any(
            (not t.builtin) or any(not g.builtin for g in t.groups) for t in ribbon.tabs
        ) or bool(self._preserved_tags) or bool(ribbon.start_from_scratch)

        if not has_custom_content and not ribbon.errors:
            self._shown = ribbon
            self._onboarding_title.configure(
                text=f"{self._host_label} document has no Custom Ribbon yet — pick a quick way to start:"
            )
            self._show_view("onboarding")
            return

        self._show_view("ribbon")
        if ribbon.errors:
            self.banner.config(text=ribbon.errors[0])
            self.banner.pack(fill="x", pady=(0, 4), before=self.preview_tab_strip)
            if self._shown is None:
                self._render(PvRibbon())
            return

        self.banner.pack_forget()
        self._shown = ribbon
        self._focus_tab_for_key(ribbon, self._selected_key)
        self._render(ribbon)

    def set_selected_key(self, key: str | None) -> None:
        """Highlight the slot matching `key` (and switch tab if needed)."""
        self._selected_key = key
        if self._view_mode != "ribbon" or self._shown is None:
            return
        prev_tab = self._active_tab_key
        self._focus_tab_for_key(self._shown, key)
        if self._active_tab_key != prev_tab:
            self._render(self._shown)
        else:
            self._apply_selection_highlights()

    def _populate_hero_recents(self, recent_files: list[str]) -> None:
        for child in self._hero_recents_row.winfo_children():
            child.destroy()
        for path in recent_files[:4]:
            name = os.path.basename(path)
            chip = create_studio_button(
                self._hero_recents_row,
                name,
                lambda p=path: self._on_open_recent(p) if self._on_open_recent else None,
                variant="chip",
                tooltip=path,
            )
            chip.pack(side="left", padx=(0, 6))

    def _focus_tab_for_key(self, ribbon: PvRibbon, key: str | None) -> None:
        if not key:
            return
        for tab in ribbon.tabs:
            if tab.key == key:
                self._active_tab_key = tab.key
                return
            for grp in tab.groups:
                if grp.key == key:
                    self._active_tab_key = tab.key
                    return
                if grp.launcher and grp.launcher.key == key:
                    self._active_tab_key = tab.key
                    return
                for col in grp.columns:
                    if col.key == key:
                        self._active_tab_key = tab.key
                        return
                    for row in col.rows:
                        for ctrl in row.items:
                            if ctrl.key == key:
                                self._active_tab_key = tab.key
                                return

    # ------------------------------------------------------------------ pools & slots
    def _init_pools(self) -> None:
        self._qat_header = tk.Label(
            self.qat_bar, text="Quick Access:", font=FONT_UI_CAPTION, bg=C_SURFACE_SUBTLE, fg=C_TEXT_MUTED
        )
        self._qat_header.pack(side="left", padx=(0, 4))
        self._qat_pool = _SlotPool(self._make_qat_slot)

        self._file_tab_lbl = tk.Label(
            self.preview_tab_strip,
            text="  File  ",
            font=FONT_UI_BODY,
            bg=C_SUCCESS,
            fg="#ffffff",
            padx=6,
            pady=3,
        )
        self._file_tab_lbl.pack(side="left")
        self._tab_pool = _SlotPool(self._make_tab_slot)

        self._add_tab_chip = tk.Label(
            self.preview_tab_strip,
            text=" + Tab ",
            font=FONT_UI_CAPTION_BOLD,
            bg=C_SURFACE_SUBTLE,
            fg=C_ACCENT,
            highlightbackground=C_BORDER,
            highlightthickness=1,
            padx=6,
            pady=2,
            cursor="hand2",
        )
        self._add_tab_chip.bind("<Button-1>", lambda _e: self.trigger_inline_add_tab())
        self._add_tab_chip.bind(
            "<Enter>",
            lambda _e: self._add_tab_chip.configure(bg=C_RADIO_SELECTED_BG, highlightbackground=C_ACCENT),
        )
        self._add_tab_chip.bind(
            "<Leave>",
            lambda _e: self._add_tab_chip.configure(bg=C_SURFACE_SUBTLE, highlightbackground=C_BORDER),
        )

        self._msg_label = tk.Label(
            self.preview_band, text="", font=FONT_UI_BODY, bg=_BG, fg=C_TEXT_MUTED
        )
        self._group_pool = _SlotPool(self._make_group_slot)

        # Ghost "+ Add Group" card placed at the right end of the active tab band
        self._add_group_card = tk.Frame(
            self.preview_band,
            bg=C_SURFACE_SUBTLE,
            highlightbackground=C_BORDER,
            highlightthickness=1,
            padx=12,
            pady=6,
            cursor="hand2",
        )
        ag_inner = tk.Frame(self._add_group_card, bg=C_SURFACE_SUBTLE, cursor="hand2")
        ag_inner.place(relx=0.5, rely=0.5, anchor="center")
        ag_ico = tk.Label(ag_inner, image=self.ui_icons.get("add_group", ""), bg=C_SURFACE_SUBTLE, cursor="hand2")
        ag_ico.pack(side="top", pady=(0, 2))
        ag_lbl = tk.Label(
            ag_inner, text="+ Add Group", font=FONT_UI_CAPTION_BOLD, bg=C_SURFACE_SUBTLE, fg=C_ACCENT, cursor="hand2"
        )
        ag_lbl.pack(side="top")
        self._add_group_card.configure(width=92, height=BAND_H + 16)
        self._add_group_card.pack_propagate(False)
        for w in (self._add_group_card, ag_inner, ag_ico, ag_lbl):
            w.bind("<Button-1>", lambda _e: self.trigger_inline_add_group())
            w.bind(
                "<Enter>",
                lambda _e, c=self._add_group_card, ws=(ag_inner, ag_ico, ag_lbl): (
                    c.configure(bg=C_RADIO_SELECTED_BG, highlightbackground=C_ACCENT),
                    [x.configure(bg=C_RADIO_SELECTED_BG) for x in ws],
                ),
            )
            w.bind(
                "<Leave>",
                lambda _e, c=self._add_group_card, ws=(ag_inner, ag_ico, ag_lbl): (
                    c.configure(bg=C_SURFACE_SUBTLE, highlightbackground=C_BORDER),
                    [x.configure(bg=C_SURFACE_SUBTLE) for x in ws],
                ),
            )

    def _pointer_in_widgets(self, widgets) -> bool:
        try:
            px, py = self.winfo_pointerxy()
            target = self.winfo_containing(px, py)
        except (tk.TclError, KeyError):
            return False
        if target is None:
            return False
        t_str = str(target)
        return any(target is w or t_str.startswith(f"{w}.") for w in widgets)

    def _bind_slot_events(self, widgets, state: dict, on_click=None) -> None:
        tip = self._tooltip
        for w in widgets:
            w.bind(
                "<Enter>",
                lambda e, s=state: tip.schedule(s["tip"], x=e.x_root, y=e.y_root) if s["tip"] else None,
                add="+",
            )
            w.bind(
                "<Leave>",
                lambda _e, ws=widgets: None if self._pointer_in_widgets(ws) else tip.hide(),
                add="+",
            )
            w.bind("<ButtonPress>", lambda _e: tip.hide(), add="+")
            w.bind(
                "<Button-1>",
                on_click
                if on_click is not None
                else (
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
        lbl = tk.Label(self.qat_bar, bg=C_SURFACE_SUBTLE, padx=2)
        slot = {"lbl": lbl, "tag": "", "key": "", "tip": "", "cursor": "", "hide": lbl.pack_forget}
        self._bind_slot_events([lbl], slot)
        return slot

    def _make_tab_slot(self) -> dict:
        lbl = tk.Label(self.preview_tab_strip, padx=8, pady=3, cursor="hand2")
        slot = {"lbl": lbl, "tab": None, "hide": lbl.pack_forget}
        lbl.bind("<Button-1>", lambda _e, s=slot: self._on_tab_click(s["tab"]) if s["tab"] else None)
        return slot

    def _make_group_slot(self) -> dict:
        box = tk.Frame(
            self.preview_band, bg=_BG, highlightbackground="#e2e8f0", highlightthickness=2, padx=4, pady=1
        )
        content = tk.Frame(box, bg=_BG)
        content.pack(side="top", fill="both", expand=True)
        spacer = tk.Frame(content, bg=_BG, width=1, height=BAND_H)
        spacer.pack(side="left")

        label_row = tk.Frame(box, bg=_BG)
        label_row.pack(side="bottom", fill="x")
        lbl = tk.Label(label_row, font=FONT_UI_CAPTION, bg=_BG, fg=C_TEXT_MUTED)
        lbl.pack(side="left", expand=True)

        add_ctrl_btn = tk.Label(
            label_row,
            text="+ Add",
            font=FONT_UI_CAPTION_BOLD,
            bg=C_RADIO_SELECTED_BG,
            fg=C_ACCENT,
            highlightbackground="#bae6fd",
            highlightthickness=1,
            padx=5,
            pady=0,
            cursor="hand2",
        )

        note = tk.Label(
            content, text="built-in", font=("Segoe UI", 8, "italic"), bg=_BUILTIN_BG, fg=_DISABLED_FG
        )
        launcher = tk.Label(label_row, text="↘", font=FONT_UI_CAPTION, bg=_BG, fg=C_TEXT_MUTED)
        launcher_state = {"tag": "dialogBoxLauncher", "key": "", "tip": "", "cursor": ""}
        self._bind_slot_events([launcher], launcher_state)

        slot = {
            "box": box,
            "content": content,
            "spacer": spacer,
            "label_row": label_row,
            "lbl": lbl,
            "add_ctrl_btn": add_ctrl_btn,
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
        add_ctrl_btn.bind(
            "<Button-1>",
            lambda _e, s=slot: (self.trigger_inline_add_control(s["key"]), "break")[1] if s["key"] else None,
        )
        add_ctrl_btn.bind(
            "<Enter>",
            lambda _e, b=add_ctrl_btn: b.configure(bg="#dbeafe", highlightbackground=C_ACCENT),
        )
        add_ctrl_btn.bind(
            "<Leave>",
            lambda _e, b=add_ctrl_btn: b.configure(bg=C_RADIO_SELECTED_BG, highlightbackground="#bae6fd"),
        )
        self._bind_slot_events([box, content, lbl, label_row], slot)
        return slot

    def _make_col_slot(self, content: tk.Frame) -> dict:
        sep = tk.Frame(content, bg="#cbd5e1", width=1)
        sep_state = {"tag": "separator", "key": "", "tip": "", "cursor": ""}
        self._bind_slot_events([sep], sep_state)

        col = tk.Frame(content, bg=_BG, highlightbackground=_BG, highlightthickness=2, padx=4, pady=1)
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
        frame = tk.Frame(parent, bg=_BG, highlightbackground=_BG, highlightthickness=2, padx=3, pady=0)
        img = tk.Label(frame, bg=_BG)
        lbl = tk.Label(frame, bg=_BG)
        field_box = tk.Frame(frame, bg=_BG, highlightbackground=C_BORDER, highlightthickness=1, height=18)
        field_box.pack_propagate(False)
        field_lbl = tk.Label(field_box, font=FONT_UI_BODY, anchor="w")
        field_arrow = tk.Label(field_box, text="▾", font=FONT_UI_CAPTION, fg=C_TEXT_MUTED)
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

    # ------------------------------------------------------------------ rendering
    def _register_highlight_target(
        self,
        key: str,
        frame: tk.Frame,
        rest_bg: str,
        rest_border: str,
        extra_widgets: tuple[tk.Widget, ...] = (),
    ) -> None:
        if not key:
            return
        self._slot_highlights.setdefault(key, []).append((frame, rest_bg, rest_border, extra_widgets))

    def _apply_selection_highlights(self) -> None:
        sel = self._selected_key
        for key, targets in self._slot_highlights.items():
            active = bool(sel and key == sel)
            for frame, rest_bg, rest_border, extra_widgets in targets:
                try:
                    if not frame.winfo_exists():
                        continue
                    target_bg = C_RADIO_SELECTED_BG if active else rest_bg
                    frame.configure(
                        highlightbackground=C_ACCENT if active else rest_border,
                        bg=target_bg,
                    )
                    for child in frame.winfo_children():
                        if isinstance(child, tk.Label):
                            child.configure(bg=target_bg)
                    for ew in extra_widgets:
                        if ew.winfo_exists():
                            ew.configure(bg=target_bg)
                except tk.TclError:
                    pass

    def _render(self, ribbon: PvRibbon) -> None:
        self._tooltip.hide()
        self._slot_highlights.clear()
        set_window_redraw(self._ribbon_frame, False)
        try:
            self._file_tab_lbl.configure(
                bg=_HOST_FILE_TAB_COLORS.get(self._host_label, C_SUCCESS)
            )
            self._render_qat(ribbon)
            tabs = ribbon.tabs
            custom_tabs = [t for t in tabs if not t.builtin]

            if self._preserved_tags:
                self._preserved_pill.configure(
                    text="Preserved: " + ", ".join(self._preserved_tags)
                )
                self._preserved_pill.pack(side="right", padx=(4, 0))
            else:
                self._preserved_pill.pack_forget()

            active = next((t for t in tabs if t.key == self._active_tab_key), None)
            if active is None:
                active = custom_tabs[0] if custom_tabs else (tabs[0] if tabs else None)
            self._active_tab_key = active.key if active else ""

            self._render_tab_strip(ribbon, active)

            self._group_pool.reset()
            self._add_group_card.pack_forget()
            if active is None:
                self._message("No visible tab — click '+ Tab' above to create your first Ribbon tab.")
            else:
                self._msg_label.pack_forget()
                prev_box = None
                for group in active.groups:
                    prev_box = self._render_group(group, prev_box)
                if self._on_add_group is not None:
                    _pack_ordered(
                        self._add_group_card,
                        prev_box,
                        self.preview_band,
                        side="left",
                        fill="y",
                        padx=(2, 4),
                    )
            self._group_pool.hide_unused()

            self._apply_selection_highlights()
            self.preview_band.update_idletasks()
            self._sync_scroll()
        finally:
            set_window_redraw(self._ribbon_frame, True)

    def _message(self, text: str) -> None:
        self._msg_label.configure(text=text)
        self._msg_label.pack(pady=24, padx=8)

    def _render_qat(self, ribbon: PvRibbon) -> None:
        self._qat_pool.reset()
        if not ribbon.qat:
            self._qat_pool.hide_unused()
            self.qat_bar.pack_forget()
            self._stage.configure(height=self._base_stage_height)
            return
        self._stage.configure(height=self._base_stage_height + 26)
        self.qat_bar.pack(fill="x", pady=(0, 3), before=self.preview_tab_strip)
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
        self._add_tab_chip.pack_forget()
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
                text=f" {text} ",
                font=("Segoe UI", 9, "bold" if is_active else "normal"),
                bg=_BG if is_active else C_CHIP_BG,
                fg=fg,
            )
            prev = _pack_ordered(lbl, prev, self.preview_tab_strip, side="left", padx=(2, 0))
        if self._on_add_tab is not None:
            _pack_ordered(self._add_tab_chip, prev, self.preview_tab_strip, side="left", padx=(6, 0), pady=2)
        self._tab_pool.hide_unused()

    def _on_tab_click(self, tab: PvTab) -> None:
        self._active_tab_key = tab.key
        if not tab.builtin:
            self._selected_key = tab.key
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
        add_btn = slot["add_ctrl_btn"]

        box.configure(bg=bg, highlightbackground="#e2e8f0", highlightthickness=1)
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
            add_btn.pack_forget()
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

        if self._on_add_control is not None:
            add_btn.pack(side="right", padx=(2, 0))
        else:
            add_btn.pack_forget()

        prev_col: tk.Widget = slot["spacer"]
        for column in group.columns:
            prev_col = self._render_column(col_pool, content, column, prev_col)
        col_pool.hide_unused()

        self._set_slot_meta(
            slot, [box, content, lbl, label_row], "group", group.key, f"Group '{title}'\nClick to edit properties"
        )
        self._register_highlight_target(group.key, box, bg, "#e2e8f0", (label_row, lbl))
        return _pack_ordered(box, prev_box, self.preview_band, side="left", fill="y", padx=(0, 4))

    def _render_column(
        self, col_pool: _SlotPool, content: tk.Frame, column: PvColumn, prev_col: tk.Widget
    ) -> tk.Widget:
        slot = col_pool.acquire()
        if column.kind == "separator":
            slot["col"].pack_forget()
            sep = slot["sep"]
            if column.key:
                self._set_slot_meta(slot["sep_state"], [sep], "separator", column.key, "Separator")
            else:
                self._set_slot_meta(slot["sep_state"], [sep], "separator", "", "")
            return _pack_ordered(sep, prev_col, content, side="left", fill="y", padx=4, pady=2)

        slot["sep"].pack_forget()
        col = slot["col"]
        col.configure(bg=_BG, highlightbackground=_BG, highlightthickness=1)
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

    def _render_large(self, col_slot: dict, ctrl: PvControl) -> None:
        fg = C_TEXT_PRIMARY if ctrl.enabled else _DISABLED_FG
        col = col_slot["col"]
        widgets = [col]
        img = col_slot["large_img"]
        lbl = col_slot["large_lbl"]

        photo = (self._icon(ctrl, 32) or self._type_icon(ctrl, 32)) if ctrl.show_image else None
        if photo is not None:
            img.configure(image=photo, bg=_BG)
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
                bg=_BG,
            )
            lbl.pack(side="top", after=img if photo is not None else None)
            widgets.append(lbl)
        else:
            lbl.pack_forget()

        self._set_slot_meta(col_slot["large_state"], widgets, ctrl.tag, ctrl.key, self._control_tip(ctrl))
        self._register_highlight_target(ctrl.key, col, _BG, _BG)

    def _render_normal(
        self, pool: _SlotPool, parent: tk.Frame, ctrl: PvControl, pad: int = 2, prev: tk.Widget | None = None
    ) -> tk.Widget:
        slot = pool.acquire()
        fg = C_TEXT_PRIMARY if ctrl.enabled else _DISABLED_FG
        frame = slot["frame"]
        frame.configure(bg=_BG, highlightbackground=_BG, highlightthickness=1)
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
            img.configure(image=photo, bg=_BG)
            prev_inner: tk.Widget | None = _pack_ordered(img, None, frame, side="left")
            widgets.append(img)
        else:
            img.pack_forget()
            prev_inner = None

        if ctrl.tag in ("dropDown", "comboBox", "editBox"):
            if ctrl.show_label and text:
                lbl.configure(text=text, font=font, fg=fg, bg=_BG)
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
                lbl.configure(text=text, font=font, fg=fg, bg=_BG)
                _pack_ordered(lbl, prev_inner, frame, side="left", padx=(2, 0))
                widgets.append(lbl)
            else:
                lbl.pack_forget()

        self._set_slot_meta(slot, widgets, ctrl.tag, ctrl.key, self._control_tip(ctrl))
        self._register_highlight_target(ctrl.key, frame, _BG, _BG)
        return _pack_ordered(frame, prev, parent, side="left", padx=pad, pady=1)

    # ------------------------------------------------------------------ helpers
    @staticmethod
    def _control_tip(ctrl: PvControl) -> str:
        """Compact Office-style ScreenTip: shown only when control carries info beyond its label."""
        supertip = (ctrl.attrs.get("supertip") or "").strip()
        screentip = (ctrl.attrs.get("screentip") or "").strip()
        macro = (ctrl.attrs.get("onAction") or ctrl.attrs.get("onChange") or "").strip()
        details: list[str] = []
        if supertip:
            details.append(supertip)
        if macro:
            details.append(f"Macro: {macro}")
        if not ctrl.enabled:
            details.append("Disabled")
        if not details and not screentip:
            return ""
        title = screentip or _display_label(ctrl) or ctrl.key
        return "\n".join([title, *details])

    def _type_icon(self, ctrl: PvControl, size: int):
        key = _TYPE_ICON.get(ctrl.tag)
        return self._vault_photo(key, size, ctrl.enabled) if key else None

    def _icon(self, ctrl: PvControl, size: int):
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

    def _evict_stale_custom_photos(self) -> None:
        valid = {(icon_id, hash(data)) for icon_id, data in self._custom_images.items()}
        stale = [
            k for k in self._photo_cache if k[0] == "custom" and (k[1], k[4]) not in valid
        ]
        for k in stale:
            self._photo_cache.pop(k, None)

    def _vault_photo(self, key: str, size: int, enabled: bool = True):
        cache_key = ("vault", key, size, enabled)
        if cache_key not in self._photo_cache:
            img = UIIconVault.get_images(size).get(key)
            if img is None:
                return None
            self._photo_cache[cache_key] = ImageTk.PhotoImage(
                _faded(img) if not enabled else img, master=self
            )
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
            self._photo_cache[cache_key] = ImageTk.PhotoImage(
                _faded(img) if not enabled else img, master=self
            )
        return self._photo_cache[cache_key]


def _faded(img: Image.Image) -> Image.Image:
    """Disabled look: same icon at 40% opacity."""
    faded = img.copy()
    faded.putalpha(faded.getchannel("A").point(lambda a: int(a * 0.4)))
    return faded
