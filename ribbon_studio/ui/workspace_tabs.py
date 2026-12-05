"""
Fluent 2 tabbed workspace container (`WorkspaceTabsPane`) hosting Properties, VBA Macros,
and Custom Icons panes with live semantic badge pills and pre-switch edit flushing.
"""

from collections.abc import Callable
import tkinter as tk

from ..config import (
    C_ACCENT,
    C_BG_CARD,
    C_BG_WINDOW,
    C_BORDER,
    C_CHIP_BG,
    C_DANGER,
    C_ERROR_BG,
    C_SUCCESS,
    C_SUCCESS_BG,
    C_SURFACE_SUBTLE,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_WARNING,
    C_WARNING_BG,
    FONT_UI_BODY,
    FONT_UI_BODY_BOLD,
    FONT_UI_CAPTION_BOLD,
)

_BADGE_STYLES = {
    "idle": (C_TEXT_MUTED, C_CHIP_BG),
    "success": (C_SUCCESS, C_SUCCESS_BG),
    "warning": (C_WARNING, C_WARNING_BG),
    "error": (C_DANGER, C_ERROR_BG),
}


class WorkspaceTabsPane(tk.Frame):
    """Tabbed Pure-GUI right workspace pane with Fluent 2 underline indicator and live badges."""

    def __init__(
        self,
        master,
        *,
        on_before_switch: Callable[[], None] | None = None,
        on_after_switch: Callable[[str], None] | None = None,
    ):
        super().__init__(master, bg=C_BG_WINDOW, highlightthickness=0)
        self._on_before_switch = on_before_switch
        self._on_after_switch = on_after_switch
        self._tabs: dict[str, dict] = {}
        self._active_key: str = ""

        self._tab_bar = tk.Frame(self, bg=C_BG_WINDOW)
        self._tab_bar.pack(side="top", fill="x", pady=(0, 0))

        self.content_area = tk.Frame(
            self,
            bg=C_BG_CARD,
            highlightbackground=C_BORDER,
            highlightthickness=1,
        )
        self.content_area.pack(side="top", fill="both", expand=True)

    def add_tab(self, key: str, title: str, widget: tk.Widget, *, icon=None) -> None:
        tab_wrap = tk.Frame(self._tab_bar, bg=C_BG_WINDOW, cursor="hand2")
        tab_wrap.pack(side="left", padx=(0, 4))

        row = tk.Frame(tab_wrap, bg=C_BG_WINDOW, padx=10, pady=5, cursor="hand2")
        row.pack(side="top", fill="x")

        ico_lbl = None
        if icon is not None:
            ico_lbl = tk.Label(row, image=icon, bg=C_BG_WINDOW, cursor="hand2")
            ico_lbl.pack(side="left", padx=(0, 5))

        lbl_title = tk.Label(
            row,
            text=title,
            font=FONT_UI_BODY,
            bg=C_BG_WINDOW,
            fg=C_TEXT_MUTED,
            cursor="hand2",
        )
        lbl_title.pack(side="left")

        lbl_badge = tk.Label(
            row,
            text="",
            font=FONT_UI_CAPTION_BOLD,
            bg=C_CHIP_BG,
            fg=C_TEXT_MUTED,
            padx=5,
            pady=0,
            cursor="hand2",
        )

        indicator = tk.Frame(tab_wrap, bg=C_BG_WINDOW, height=2)
        indicator.pack(side="bottom", fill="x")

        widgets = [w for w in (tab_wrap, row, ico_lbl, lbl_title, lbl_badge) if w is not None]
        entry = {
            "key": key,
            "wrap": tab_wrap,
            "row": row,
            "ico": ico_lbl,
            "title": lbl_title,
            "badge": lbl_badge,
            "badge_text": "",
            "indicator": indicator,
            "widget": widget,
            "widgets": widgets,
        }
        self._tabs[key] = entry

        def _click(_e=None, k=key):
            self.select_tab(k)

        def _enter(_e=None, k=key):
            if k != self._active_key:
                self._paint_tab_bg(k, C_SURFACE_SUBTLE)

        def _leave(_e=None, k=key):
            if k != self._active_key:
                self._paint_tab_bg(k, C_BG_WINDOW)

        for w in widgets:
            w.bind("<Button-1>", _click, add="+")
            w.bind("<Enter>", _enter, add="+")
            w.bind("<Leave>", _leave, add="+")

        if not self._active_key:
            self.select_tab(key)

    def _paint_tab_bg(self, key: str, bg: str) -> None:
        entry = self._tabs.get(key)
        if not entry:
            return
        entry["wrap"].configure(bg=bg)
        entry["row"].configure(bg=bg)
        entry["title"].configure(bg=bg)
        if entry["ico"] is not None:
            entry["ico"].configure(bg=bg)

    def select_tab(self, key: str) -> None:
        if key not in self._tabs:
            return
        if self._active_key and self._active_key != key and callable(self._on_before_switch):
            self._on_before_switch()

        self._active_key = key
        for k, entry in self._tabs.items():
            active = k == key
            bg = C_BG_CARD if active else C_BG_WINDOW
            self._paint_tab_bg(k, bg)
            entry["title"].configure(
                font=FONT_UI_BODY_BOLD if active else FONT_UI_BODY,
                fg=C_ACCENT if active else C_TEXT_MUTED,
            )
            entry["indicator"].configure(bg=C_ACCENT if active else C_BG_WINDOW)
            w: tk.Widget = entry["widget"]
            if active:
                if not w.winfo_manager():
                    w.pack(fill="both", expand=True)
            else:
                if w.winfo_manager():
                    w.pack_forget()

        if callable(self._on_after_switch):
            self._on_after_switch(key)

    def active_tab(self) -> str:
        return self._active_key

    def set_badge(self, key: str, text: str, level: str = "idle") -> None:
        entry = self._tabs.get(key)
        if not entry:
            return
        clean = (text or "").strip()
        entry["badge_text"] = clean
        badge: tk.Label = entry["badge"]
        if not clean:
            if badge.winfo_manager():
                badge.pack_forget()
            return
        fg, bg = _BADGE_STYLES.get(level, _BADGE_STYLES["idle"])
        badge.configure(text=clean, fg=fg, bg=bg)
        if not badge.winfo_manager():
            badge.pack(side="left", padx=(6, 0))

    def badge_text(self, key: str) -> str:
        entry = self._tabs.get(key)
        return entry["badge_text"] if entry else ""
