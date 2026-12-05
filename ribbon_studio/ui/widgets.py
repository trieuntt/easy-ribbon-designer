"""
Reusable Tkinter UI helpers and flat popup/menu controls.
"""

from collections.abc import Callable
import ctypes
from ctypes import wintypes
import os
import tkinter as tk
from tkinter import font as tkfont, ttk

from ..config import (
    C_ACCENT,
    C_ACCENT_HOVER,
    C_BG_CARD,
    C_BORDER,
    C_BORDER_FOCUS,
    C_BORDER_HOVER,
    C_BTN_DISABLED_FG,
    C_BTN_NORMAL_ACTIVE,
    C_BTN_NORMAL_BG,
    C_BTN_NORMAL_FG,
    C_CHIP_BG,
    C_CHIP_HOVER,
    C_DANGER,
    C_DANGER_HOVER,
    C_RADIO_SELECTED_BG,
    C_SEL_BG,
    C_SEL_FG,
    C_SURFACE_MUTED,
    C_SURFACE_SUBTLE,
    C_TEXT_DISABLED,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_TEXT_SECONDARY,
    C_TREE_HOVER_BG,
    C_TREE_SEL_BG,
    C_TREE_SEL_FG,
    FONT_UI_BODY,
    FONT_UI_BODY_BOLD,
    FONT_UI_CAPTION,
)
from .tooltip import apply_win32_popup_chrome, attach_tooltip, get_monitor_work_area

_REDRAW_API = None


def _get_redraw_api():
    global _REDRAW_API
    if _REDRAW_API is not None:
        return _REDRAW_API
    if os.name != "nt":
        return None
    try:
        u32 = ctypes.WinDLL("user32", use_last_error=True)
        u32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        u32.SendMessageW.restype = ctypes.c_ssize_t
        u32.RedrawWindow.argtypes = [wintypes.HWND, ctypes.c_void_p, wintypes.HRGN, wintypes.UINT]
        u32.RedrawWindow.restype = wintypes.BOOL
        _REDRAW_API = u32
    except Exception:
        _REDRAW_API = None
    return _REDRAW_API


def set_window_redraw(widget: tk.Misc, enabled: bool) -> None:
    """Pause/resume Win32 WM_SETREDRAW on a container widget to prevent multi-widget flicker."""
    u32 = _get_redraw_api()
    if u32 is None:
        return
    try:
        if not widget.winfo_ismapped():
            return
        hwnd = int(widget.winfo_id())
        if not hwnd:
            return
        u32.SendMessageW(hwnd, 0x000B, 1 if enabled else 0, 0)
        if enabled:
            u32.RedrawWindow(hwnd, None, 0, 0x0081)
    except (tk.TclError, OSError):
        pass


def bind_flat_entry_box(
    box: tk.Frame,
    entry: tk.Entry,
    *,
    normal_border: str = C_BORDER,
    hover_border: str = C_BORDER_HOVER,
    focus_border: str = C_BORDER_FOCUS,
) -> None:
    """
    Style a flat `tk.Entry` inside a 1px bordered `tk.Frame` (`box`) so that:
    - `entry` has zero internal border (`relief="flat", bd=0, highlightthickness=0`),
      completely preventing the Win32 inner black border when focused.
    - `box` displays a crisp 1px border that turns `focus_border` (Sky Blue) on `<FocusIn>`,
      `hover_border` on pointer hover when unfocused, and `normal_border` on `<FocusOut>`.
    """
    entry.configure(
        relief="flat",
        bd=0,
        highlightthickness=0,
        insertbackground=C_TEXT_PRIMARY,
    )
    box.configure(
        bd=0,
        relief="flat",
        highlightthickness=1,
        highlightbackground=normal_border,
        highlightcolor=focus_border,
        cursor="xterm",
    )
    box._entry_normal_border = normal_border  # type: ignore[attr-defined]
    box._entry_focus_border = focus_border  # type: ignore[attr-defined]
    box._entry_error_active = False  # type: ignore[attr-defined]

    def _has_focus() -> bool:
        try:
            return entry.focus_get() is entry
        except (tk.TclError, KeyError):
            return False

    def _on_focus_in(_e=None) -> None:
        if getattr(box, "_entry_error_active", False):
            return
        try:
            box.configure(highlightbackground=focus_border, highlightcolor=focus_border)
        except tk.TclError:
            pass

    def _on_focus_out(_e=None) -> None:
        if getattr(box, "_entry_error_active", False):
            return
        try:
            box.configure(highlightbackground=normal_border, highlightcolor=focus_border)
        except tk.TclError:
            pass

    def _on_enter(_e=None) -> None:
        if not _has_focus() and not getattr(box, "_entry_error_active", False):
            try:
                box.configure(highlightbackground=hover_border)
            except tk.TclError:
                pass

    def _on_leave(_e=None) -> None:
        if not _has_focus() and not getattr(box, "_entry_error_active", False):
            try:
                box.configure(highlightbackground=normal_border)
            except tk.TclError:
                pass

    def _on_key_edit(event=None) -> None:
        if event is not None and event.keysym in ("Return", "KP_Enter", "Tab", "Shift_L", "Shift_R"):
            return
        if getattr(box, "_entry_error_active", False):
            set_flat_box_error(box, False)

    entry.bind("<FocusIn>", _on_focus_in, add="+")
    entry.bind("<FocusOut>", _on_focus_out, add="+")
    entry.bind("<KeyRelease>", _on_key_edit, add="+")
    for w in (box, entry):
        w.bind("<Enter>", _on_enter, add="+")
        w.bind("<Leave>", _on_leave, add="+")
    box.bind("<Button-1>", lambda _e: entry.focus_set(), add="+")


def set_flat_box_error(box: tk.Misc, active: bool = True, *, auto_clear_ms: int = 0) -> None:
    """Highlight a `bind_flat_entry_box` / `FlatSelector` frame in `C_DANGER` on validation failure."""
    if hasattr(box, "set_error"):
        box.set_error(active, auto_clear_ms=auto_clear_ms)  # type: ignore[attr-defined]
        return
    job = getattr(box, "_entry_error_job", None)
    if job is not None:
        try:
            box.after_cancel(job)
        except tk.TclError:
            pass
        box._entry_error_job = None  # type: ignore[attr-defined]
    box._entry_error_active = bool(active)  # type: ignore[attr-defined]
    try:
        if active:
            box.configure(highlightbackground=C_DANGER, highlightcolor=C_DANGER)  # type: ignore[call-arg]
            if auto_clear_ms > 0:
                box._entry_error_job = box.after(  # type: ignore[attr-defined]
                    auto_clear_ms, lambda: set_flat_box_error(box, False)
                )
        else:
            normal = getattr(box, "_entry_normal_border", C_BORDER)
            focus = getattr(box, "_entry_focus_border", C_BORDER_FOCUS)
            box.configure(highlightbackground=normal, highlightcolor=focus)  # type: ignore[call-arg]
    except tk.TclError:
        pass


def bind_flat_listbox_container(
    box: tk.Frame,
    widget: tk.Widget,
    *,
    normal_border: str = C_BORDER,
    focus_border: str = C_BORDER_FOCUS,
) -> None:
    """Wrap a `Listbox` or `Treeview` + scrollbar inside a unified 1px focus-aware container."""
    box.configure(
        bd=0,
        relief="flat",
        highlightthickness=1,
        highlightbackground=normal_border,
        highlightcolor=focus_border,
    )
    if isinstance(widget, tk.Listbox):
        widget.configure(relief="flat", bd=0, highlightthickness=0)

    def _on_focus_in(_e=None) -> None:
        try:
            box.configure(highlightbackground=focus_border, highlightcolor=focus_border)
        except tk.TclError:
            pass

    def _on_focus_out(_e=None) -> None:
        try:
            box.configure(highlightbackground=normal_border, highlightcolor=focus_border)
        except tk.TclError:
            pass

    widget.bind("<FocusIn>", _on_focus_in, add="+")
    widget.bind("<FocusOut>", _on_focus_out, add="+")

def bind_hover(
    widget,
    normal_bg: str,
    hover_bg: str,
    normal_fg: str | None = None,
    hover_fg: str | None = None,
) -> None:
    """Attach smooth hover background (and optional foreground) transitions."""
    try:
        if normal_fg is not None and hover_fg is not None:
            widget.bind("<Enter>", lambda _e: widget.config(bg=hover_bg, fg=hover_fg), add="+")
            widget.bind("<Leave>", lambda _e: widget.config(bg=normal_bg, fg=normal_fg), add="+")
        else:
            widget.bind("<Enter>", lambda _e: widget.config(bg=hover_bg), add="+")
            widget.bind("<Leave>", lambda _e: widget.config(bg=normal_bg), add="+")
    except Exception:
        pass


# One style for every studio button: grey surface, dark text; hover = darker grey;
# disabled = same surface, dimmed text.
BUTTON_FONT = FONT_UI_BODY
BUTTON_PADX = 12
BUTTON_PADY = 4
_BASE_ICON_SIZE = 16  # icon size at 100% display scaling


def icon_size_for(dpi_scale: float, text_line: int) -> int:
    """
    16 px at 100% display scaling, scaled with the DPI, but never taller than the button's
    text line - so icons grow without changing the button height.
    """
    return max(_BASE_ICON_SIZE, min(round(_BASE_ICON_SIZE * dpi_scale), text_line))


def button_icon_size(widget) -> int:
    """Icon size of studio buttons on this display (cached per Tk interpreter)."""
    root = widget._root()
    size = getattr(root, "_studio_button_icon_size", None)
    if size is None:
        dpi_scale = float(root.tk.call("tk", "scaling")) / (96 / 72)
        line = tkfont.Font(root=root, family="Segoe UI", size=9).metrics("linespace")
        size = icon_size_for(dpi_scale, line)
        root._studio_button_icon_size = size
    return size


def _height_spacer(widget) -> tk.PhotoImage:
    """Transparent 1px-wide image (one per Tk interpreter) that gives every button the same height."""
    root = widget._root()
    spacer = getattr(root, "_studio_button_spacer", None)
    if spacer is None:
        spacer = tk.PhotoImage(master=root, width=1, height=button_icon_size(widget))
        root._studio_button_spacer = spacer
    return spacer


_BUTTON_VARIANTS: dict[str, tuple[str, str, str, str, str, str | None]] = {
    # variant: (normal_bg, hover_bg, normal_fg, disabled_bg, disabled_fg, idle_border_override)
    "secondary": (C_BTN_NORMAL_BG, C_BTN_NORMAL_ACTIVE, C_BTN_NORMAL_FG, C_BTN_NORMAL_BG, C_BTN_DISABLED_FG, None),
    "primary": (C_ACCENT, C_ACCENT_HOVER, "#ffffff", C_BTN_NORMAL_BG, C_BTN_DISABLED_FG, None),
    "danger": (C_DANGER, C_DANGER_HOVER, "#ffffff", C_BTN_NORMAL_BG, C_BTN_DISABLED_FG, None),
    "danger_subtle": ("#fef2f2", "#fee2e2", C_DANGER, C_SURFACE_SUBTLE, C_TEXT_DISABLED, "#fecaca"),
    "chip": (C_CHIP_BG, C_CHIP_HOVER, C_TEXT_PRIMARY, C_SURFACE_SUBTLE, C_TEXT_DISABLED, C_BORDER),
}


class StudioButton(tk.Button):
    """
    Flat studio button with optional vector icon, logical disabled state, and clean variants.

    Keeping the underlying Tk widget at `state="normal"` avoids Win32 Tk's disabled-image
    stipple pass while preserving `tk.Button` geometry, `cget`, `configure`, `invoke`, and
    keyboard behavior.
    """

    def __init__(
        self,
        parent,
        text: str,
        command=None,
        *,
        variant: str = "secondary",
        primary: bool = False,
        danger: bool = False,
        icon=None,
        disabled_icon=None,
        padx: int | None = None,
        pady: int | None = None,
    ) -> None:
        resolved = "danger" if danger else ("primary" if primary else variant)
        self._variant = resolved if resolved in _BUTTON_VARIANTS else "secondary"
        self._apply_variant_tokens()

        self._logical_state = "normal"
        self._hovered = False
        self._user_command = command
        self._icon = icon
        self._disabled_icon = disabled_icon or icon

        has_icon = icon is not None
        has_text = bool(text)
        display_text = f" {text}" if (has_icon and has_text) else text
        img = icon if has_icon else _height_spacer(parent)
        compound = "left" if (has_icon and has_text) else "center"
        eff_padx = (
            padx
            if padx is not None
            else (5 if (has_icon and not has_text) else (10 if has_icon else BUTTON_PADX))
        )
        eff_pady = pady if pady is not None else BUTTON_PADY

        extra_geom: dict = {}
        if has_icon and not has_text:
            # Win32 Tk ignores padx/pady on image-only buttons unless explicit pixel
            # width/height are provided, shrinking hit targets to the raw icon size.
            extra_geom["width"] = max(24, icon.width() + eff_padx * 2)
            extra_geom["height"] = max(22, icon.height() + eff_pady * 2)

        super().__init__(
            parent,
            text=display_text,
            font=BUTTON_FONT,
            bg=self._normal_bg,
            fg=self._normal_fg,
            activebackground=self._hover_bg,
            activeforeground=self._normal_fg,
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=self._idle_border or self._normal_bg,
            highlightcolor=C_BORDER_FOCUS,
            padx=eff_padx,
            pady=eff_pady,
            cursor="hand2",
            takefocus=1,
            command=self._dispatch,
            image=img,
            compound=compound,
            disabledforeground=self._disabled_fg,
            anchor="center",
            justify="center",
            **extra_geom,
        )

        self.bind("<Enter>", self._on_enter, add="+")
        self.bind("<Leave>", self._on_leave, add="+")
        self.bind("<FocusIn>", lambda _e: self._sync_chrome(), add="+")
        self.bind("<FocusOut>", lambda _e: self._sync_chrome(), add="+")
        self.bind("<ButtonPress-1>", self._guard_disabled)
        self.bind("<ButtonRelease-1>", self._guard_disabled)
        self.bind("<space>", self._guard_disabled)
        self.bind("<Return>", self._on_return)
        self.bind("<KP_Enter>", self._on_return)

    def _apply_variant_tokens(self) -> None:
        (
            self._normal_bg,
            self._hover_bg,
            self._normal_fg,
            self._disabled_bg,
            self._disabled_fg,
            self._idle_border,
        ) = _BUTTON_VARIANTS[self._variant]

    def set_variant(self, variant: str) -> None:
        resolved = variant if variant in _BUTTON_VARIANTS else "secondary"
        if resolved == self._variant:
            return
        self._variant = resolved
        self._apply_variant_tokens()
        self._sync_chrome()

    def _dispatch(self) -> None:
        if self._logical_state != "disabled" and callable(self._user_command):
            self._user_command()

    def _guard_disabled(self, _event=None) -> str | None:
        if self._logical_state == "disabled":
            return "break"
        return None

    def _on_return(self, _event=None) -> str:
        if self._logical_state != "disabled":
            self.invoke()
        return "break"

    def _has_focus(self) -> bool:
        try:
            return self.focus_get() is self
        except (tk.TclError, KeyError):
            return False

    def _sync_chrome(self) -> None:
        disabled = self._logical_state == "disabled"
        if disabled:
            bg = self._disabled_bg
            fg = self._disabled_fg
            active_bg = self._disabled_bg
            active_fg = self._disabled_fg
            border = self._idle_border or self._disabled_bg
            cursor = "arrow"
            takefocus = 0
        else:
            bg = self._hover_bg if self._hovered else self._normal_bg
            fg = self._normal_fg
            active_bg = self._hover_bg
            active_fg = self._normal_fg
            border = C_BORDER_FOCUS if self._has_focus() else (self._idle_border or bg)
            cursor = "hand2"
            takefocus = 1
        try:
            opts: dict = {
                "bg": bg,
                "fg": fg,
                "activebackground": active_bg,
                "activeforeground": active_fg,
                "highlightbackground": border,
                "cursor": cursor,
                "takefocus": takefocus,
            }
            if self._icon is not None:
                opts["image"] = self._disabled_icon if disabled else self._icon
            super().configure(**opts)
        except tk.TclError:
            pass

    def _on_enter(self, _e=None) -> None:
        self._hovered = True
        self._sync_chrome()

    def _on_leave(self, _e=None) -> None:
        self._hovered = False
        self._sync_chrome()

    def invoke(self):
        if self._logical_state == "disabled":
            return ""
        self._dispatch()
        return ""

    def cget(self, key: str):
        if key == "state":
            return self._logical_state
        if key in ("fg", "foreground") and self._logical_state == "disabled":
            return self._normal_fg
        return super().cget(key)

    __getitem__ = cget

    def configure(self, cnf=None, **kw):
        merged = dict(cnf) if isinstance(cnf, dict) else {}
        merged.update(kw)
        if not merged:
            return super().configure()
        state_changed = False
        if "state" in merged:
            new_state = str(merged.pop("state"))
            self._logical_state = "disabled" if new_state == "disabled" else new_state
            state_changed = True
        if "command" in merged:
            self._user_command = merged.pop("command")
        res = super().configure(merged) if merged else None
        if state_changed:
            self._sync_chrome()
        return res

    config = configure


def create_studio_button(
    parent,
    text: str,
    command=None,
    *,
    tooltip: str | Callable[[], str] | None = None,
    tooltip_shortcut: str = "",
    primary: bool = False,
    danger: bool = False,
    variant: str = "secondary",
    icon=None,
    disabled_icon=None,
    padx: int | None = None,
    pady: int | None = None,
) -> StudioButton:
    """
    Build a flat studio button with optional vector icon, uniform height,
    keyboard focus ring, and primary / danger / danger_subtle / chip / secondary styling.
    """
    btn = StudioButton(
        parent,
        text,
        command,
        variant=variant,
        primary=primary,
        danger=danger,
        icon=icon,
        disabled_icon=disabled_icon,
        padx=padx,
        pady=pady,
    )
    if tooltip:
        attach_tooltip(btn, tooltip, shortcut=tooltip_shortcut)
    return btn


def center_modal(window: tk.Toplevel, width: int, height: int, resizable: bool = False) -> None:
    """Center a modal Toplevel window and reveal it once at its final geometry (no initial-position flash)."""
    master = window.master
    if master is not None:
        try:
            top_master = master.winfo_toplevel()
            if top_master is not window and top_master.winfo_exists() and top_master.state() != "withdrawn":
                window.transient(top_master)
        except tk.TclError:
            pass
    scr_w = window.winfo_screenwidth()
    scr_h = window.winfo_screenheight()
    x = max(0, (scr_w - width) // 2)
    y = max(0, (scr_h - height) // 2)
    window.geometry(f"{width}x{height}+{x}+{y}")
    window.resizable(resizable, resizable)
    window.update_idletasks()
    if window.state() == "withdrawn":
        window.deiconify()
    window.lift()
    window.grab_set()


class _BaseFlatPopup(tk.Toplevel):
    """
    Shared borderless Slate & Sky popup shell with Win32 non-activating chrome
    (`WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW`), multi-monitor work-area clamping,
    and an off-screen child focus-catcher owned by the main window so keyboard
    navigation works cleanly without ever dimming the main window title bar or
    leaking keystrokes into focused child widgets.
    """

    def __init__(self, master: tk.Misc, *, padx: int = 3, pady: int = 3) -> None:
        super().__init__(master)
        self._popup_root = master.winfo_toplevel()
        self._win32_styled: bool = False
        self.withdraw()
        self.overrideredirect(True)
        try:
            self.attributes("-topmost", True)
        except tk.TclError:
            pass
        self.configure(
            bg=C_BG_CARD,
            bd=0,
            relief="flat",
            highlightbackground=C_BORDER,
            highlightcolor=C_BORDER,
            highlightthickness=1,
        )
        self.container = tk.Frame(self, bg=C_BG_CARD, padx=padx, pady=pady)
        self.container.pack(fill="both", expand=True)

    def _apply_win32_noactivate(self) -> None:
        if self._win32_styled:
            return
        self._win32_styled = True
        dwm_rounded = apply_win32_popup_chrome(self, click_through=False)
        if dwm_rounded:
            try:
                self.configure(highlightthickness=0)
            except tk.TclError:
                pass

    def _ensure_focus_catcher(self) -> tk.Frame:
        root = self._popup_root
        catcher = getattr(root, "_flat_popup_focus_catcher", None)
        if catcher is not None:
            try:
                if catcher.winfo_exists():
                    return catcher
            except tk.TclError:
                pass

        catcher = tk.Frame(root, width=1, height=1, bd=0, highlightthickness=0, takefocus=0)
        catcher.place(x=-10, y=-10)

        def _dispatch(event):
            active = getattr(root, "_active_flat_popup", None)
            if active is None:
                return None
            try:
                if not active.winfo_exists() or not active.winfo_ismapped():
                    setattr(root, "_active_flat_popup", None)
                    return None
            except tk.TclError:
                setattr(root, "_active_flat_popup", None)
                return None
            res = active._handle_popup_key(event.keysym)
            return res if res is not None else "break"

        for seq in ("<Escape>", "<Up>", "<Down>", "<Left>", "<Right>", "<Return>", "<KP_Enter>", "<space>"):
            catcher.bind(seq, _dispatch)

        setattr(root, "_flat_popup_focus_catcher", catcher)
        return catcher

    def _register_active_popup(self) -> None:
        if getattr(self, "_parent_menu", None) is not None:
            return
        root = self._popup_root
        catcher = self._ensure_focus_catcher()
        try:
            cur_focus = root.focus_get()
        except (tk.TclError, KeyError):
            cur_focus = None
        if cur_focus is not None and cur_focus is not catcher:
            setattr(root, "_flat_popup_prev_focus", cur_focus)
        setattr(root, "_active_flat_popup", self)
        try:
            catcher.focus_set()
        except tk.TclError:
            pass

    def _unregister_active_popup(self) -> None:
        root = self._popup_root
        if getattr(root, "_active_flat_popup", None) is not self:
            return
        setattr(root, "_active_flat_popup", None)
        catcher = getattr(root, "_flat_popup_focus_catcher", None)
        prev = getattr(root, "_flat_popup_prev_focus", None)
        setattr(root, "_flat_popup_prev_focus", None)
        try:
            if catcher is not None and root.focus_get() is catcher:
                if prev is not None and prev.winfo_exists():
                    prev.focus_set()
                else:
                    root.focus_set()
        except (tk.TclError, KeyError):
            pass

    def _handle_popup_key(self, _keysym: str) -> str | None:
        return None

    def _pointer_inside_widget(self, widget: tk.Misc) -> bool:
        try:
            if not widget.winfo_exists():
                return False
            px, py = self.winfo_pointerxy()
            target = self.winfo_containing(px, py)
        except (tk.TclError, KeyError):
            return False
        if target is None:
            return False
        return target is widget or str(target).startswith(f"{widget}.")

    def _place_popup(
        self,
        x: int,
        y: int,
        *,
        min_width: int = 180,
        above_anchor_y: int | None = None,
        flip_anchor_x: int | None = None,
    ) -> None:
        self.update_idletasks()
        self._apply_win32_noactivate()
        req_w = max(min_width, self.container.winfo_reqwidth() + 2)
        req_h = self.container.winfo_reqheight() + 2
        mon_l, mon_t, mon_r, mon_b = get_monitor_work_area(self, x, y)

        if x + req_w > mon_r - 8:
            if flip_anchor_x is not None:
                x = max(mon_l + 8, flip_anchor_x - req_w)
            else:
                x = max(mon_l + 8, mon_r - req_w - 8)
        x = max(mon_l + 8, x)

        if y + req_h > mon_b - 6:
            if above_anchor_y is not None:
                y = max(mon_t + 8, above_anchor_y - req_h)
            else:
                y = max(mon_t + 8, mon_b - req_h - 6)
        y = max(mon_t + 8, y)

        self.geometry(f"{req_w}x{req_h}+{x}+{y}")
        self.deiconify()
        self.lift()
        self._register_active_popup()


class FlatDropdownMenu(_BaseFlatPopup):
    """
    Modern flat dropdown popup matching Slate & Sky-Blue light palette.
    Replaces native Win32 Combobox popdown listbox (which ignores custom hover/borders).
    """

    def __init__(self, master):
        super().__init__(master, padx=3, pady=3)
        self._items: list[tuple[str, tk.Widget]] = []
        self._item_meta: list[dict[str, object]] = []
        self._active_combo: ttk.Combobox | None = None
        self._kbd_idx: int | None = None
        self._focus_check_job: str | None = None

        def _on_escape(_event):
            combo = self._active_combo
            self.close()
            if combo is not None:
                try:
                    combo.focus_set()
                except tk.TclError:
                    pass

        self.bind("<Escape>", _on_escape)
        self.bind("<Down>", lambda _e: self._move_selection(1))
        self.bind("<Up>", lambda _e: self._move_selection(-1))
        self.bind("<Return>", lambda _e: self._activate_selection())
        self.bind("<KP_Enter>", lambda _e: self._activate_selection())
        self.bind("<space>", lambda _e: self._activate_selection())
        self.bind("<Destroy>", self._on_destroy)
        self._on_escape_cb = _on_escape
        master.bind("<FocusOut>", self._on_focus_out, add="+")
        master.bind("<Button-1>", self._on_master_click, add="+")
        master.bind("<Configure>", self._on_master_configure, add="+")

    def _cancel_focus_check(self) -> None:
        if self._focus_check_job is not None:
            try:
                self.after_cancel(self._focus_check_job)
            except tk.TclError:
                pass
            self._focus_check_job = None

    def _on_destroy(self, event=None) -> None:
        if event is not None and event.widget is not self:
            return
        self._cancel_focus_check()

    def _on_master_configure(self, event) -> None:
        if event.widget is self._popup_root and self.winfo_ismapped():
            self.close()

    def _handle_popup_key(self, keysym: str) -> str | None:
        if keysym == "Escape":
            self._on_escape_cb(None)
            return "break"
        if keysym == "Down":
            return self._move_selection(1)
        if keysym == "Up":
            return self._move_selection(-1)
        if keysym in ("Return", "KP_Enter", "space"):
            return self._activate_selection()
        return None

    def _on_focus_out(self, _event) -> None:
        try:
            if not self.winfo_exists() or not self.winfo_ismapped():
                return
        except tk.TclError:
            return
        self._cancel_focus_check()
        try:
            self._focus_check_job = self.after(20, self._check_focus)
        except tk.TclError:
            self._focus_check_job = None

    def _pointer_over_active_combo(self) -> bool:
        if self._active_combo is None:
            return False
        return self._pointer_inside_widget(self._active_combo)

    def _check_focus(self) -> None:
        self._focus_check_job = None
        try:
            if not self.winfo_exists() or not self.winfo_ismapped():
                return
        except tk.TclError:
            return
        if self._pointer_over_active_combo():
            return
        try:
            focused = self._popup_root.focus_get()
        except (tk.TclError, KeyError):
            focused = None
        if focused is None or (
            focused.winfo_toplevel() is not self._popup_root
            and focused is not self
            and not str(focused).startswith(f"{self}.")
        ):
            self.close()

    def _on_master_click(self, event) -> None:
        try:
            if not self.winfo_exists() or not self.winfo_ismapped():
                return
        except tk.TclError:
            return
        w = event.widget
        active = self._active_combo
        if (
            w is not self
            and w is not active
            and not str(w).startswith(f"{self}.")
            and (active is None or not str(w).startswith(f"{active}."))
        ):
            self.close()

    def close(self) -> None:
        self._cancel_focus_check()
        if self._active_combo is not None:
            try:
                if isinstance(self._active_combo, ttk.Combobox):
                    self._active_combo.state(["!pressed"])
                elif hasattr(self._active_combo, "_set_pressed"):
                    self._active_combo._set_pressed(False)
            except tk.TclError:
                pass
        self._active_combo = None
        self._unregister_active_popup()
        try:
            if self.winfo_exists() and self.winfo_ismapped():
                self.withdraw()
        except tk.TclError:
            pass

    def delete(self, _start, _end=None) -> None:
        for child in self.container.winfo_children():
            child.destroy()
        self._items.clear()
        self._item_meta.clear()
        self._kbd_idx = None

    def index(self, idx):
        if idx == "end":
            return len(self._items) - 1 if self._items else None
        return idx

    def _paint_idx(self, idx: int, hovered: bool) -> None:
        if not (0 <= idx < len(self._item_meta)):
            return
        meta = self._item_meta[idx]
        if not meta.get("enabled"):
            return
        lbl: tk.Label = meta["widget"]  # type: ignore[assignment]
        bg = C_SEL_BG if hovered else meta["base_bg"]
        fg = C_SEL_FG if hovered else meta["base_fg"]
        lbl.config(bg=bg, fg=fg)

    def _set_kbd_idx(self, idx: int | None) -> None:
        if self._kbd_idx is not None and self._kbd_idx != idx:
            self._paint_idx(self._kbd_idx, False)
        self._kbd_idx = idx
        if idx is not None:
            self._paint_idx(idx, True)

    def _move_selection(self, delta: int) -> str:
        enabled = [i for i, m in enumerate(self._item_meta) if m.get("enabled")]
        if not enabled:
            return "break"
        if self._kbd_idx not in enabled:
            nxt = enabled[0] if delta >= 0 else enabled[-1]
        else:
            pos = (enabled.index(self._kbd_idx) + delta) % len(enabled)
            nxt = enabled[pos]
        self._set_kbd_idx(nxt)
        return "break"

    def _activate_selection(self) -> str:
        if self._kbd_idx is not None and 0 <= self._kbd_idx < len(self._item_meta):
            meta = self._item_meta[self._kbd_idx]
            cmd = meta.get("command")
            if meta.get("enabled"):
                self.close()
                if callable(cmd):
                    self.master.after(1, cmd)
        return "break"

    def add_separator(self) -> None:
        sep = tk.Frame(self.container, bg=C_BORDER, height=1, bd=0)
        sep.pack(fill="x", padx=6, pady=3)
        self._items.append(("separator", sep))
        self._item_meta.append({"enabled": False})

    def add_command(
        self,
        label: str = "",
        command=None,
        state: str = "normal",
        selected: bool = False,
    ) -> None:
        enabled = state == "normal"
        base_bg = C_RADIO_SELECTED_BG if (enabled and selected) else C_BG_CARD
        base_fg = (
            C_SEL_FG
            if (enabled and selected)
            else (C_TEXT_PRIMARY if enabled else C_TEXT_MUTED)
        )
        font_spec = FONT_UI_BODY_BOLD if (enabled and selected) else FONT_UI_BODY
        lbl = tk.Label(
            self.container,
            text=label,
            font=font_spec,
            bg=base_bg,
            fg=base_fg,
            anchor="w",
            padx=10,
            pady=3,
            cursor="hand2" if enabled else "arrow",
        )
        lbl.pack(fill="x")
        idx = len(self._items)
        self._item_meta.append(
            {
                "enabled": enabled,
                "widget": lbl,
                "base_bg": base_bg,
                "base_fg": base_fg,
                "command": command,
                "selected": selected,
            }
        )
        if enabled and selected:
            self._kbd_idx = idx

        if enabled:
            def on_enter(_e, i=idx):
                self._set_kbd_idx(i)

            def on_leave(_e, i=idx):
                if self._kbd_idx == i:
                    self._set_kbd_idx(None)

            def on_click(_e, cmd=command):
                self.close()
                if cmd:
                    self.master.after(1, cmd)
                return "break"

            lbl.bind("<Enter>", on_enter)
            lbl.bind("<Leave>", on_leave)
            lbl.bind("<ButtonRelease-1>", on_click)

        self._items.append(("command", lbl))

    def popup_for_combobox(self, combo) -> None:
        menu_bar = getattr(self.master, "_flat_menu_bar", None)
        if menu_bar is not None:
            menu_bar.close_all()

        if self.winfo_ismapped() and self._active_combo is combo:
            self.close()
            try:
                combo.focus_set()
            except tk.TclError:
                pass
            return

        self.close()
        self._active_combo = combo
        if isinstance(combo, ttk.Combobox):
            combo.state(["pressed"])
        elif hasattr(combo, "_set_pressed"):
            combo._set_pressed(True)
        self.delete(0, "end")
        values = list(combo["values"])
        if isinstance(combo, ttk.Combobox):
            cur_idx = combo.current()
        else:
            cur_val = combo.get()
            cur_idx = values.index(cur_val) if cur_val in values else -1

        def _select_idx(idx: int):
            if isinstance(combo, ttk.Combobox):
                combo.current(idx)
            else:
                combo.set(str(values[idx]))
            combo.event_generate("<<ComboboxSelected>>")
            try:
                combo.focus_set()
            except tk.TclError:
                pass

        for i, val in enumerate(values):
            self.add_command(
                label=str(val),
                command=lambda idx=i: _select_idx(idx),
                state="normal",
                selected=(i == cur_idx),
            )

        combo.update_idletasks()
        x = combo.winfo_rootx()
        below_y = combo.winfo_rooty() + combo.winfo_height() + 2
        self._place_popup(
            x,
            below_y,
            min_width=max(210, combo.winfo_width()),
            above_anchor_y=combo.winfo_rooty() - 2,
        )


# Widgets whose own click binding takes the keyboard focus (a Text only when editable).
_FOCUS_ON_CLICK_CLASSES = ("Entry", "TEntry", "Spinbox", "TSpinbox", "Listbox", "TCombobox")


def _takes_focus_on_click(widget) -> bool:
    try:
        cls = widget.winfo_class()
        return cls in _FOCUS_ON_CLICK_CLASSES or (
            cls == "Text" and str(widget.cget("state")) == "normal"
        )
    except (tk.TclError, AttributeError):
        return False


def _release_combobox_focus_on_click_away(window: tk.Misc) -> None:
    """
    Clicking a label, frame, button or read-only text does not move the Tk focus, so a
    dropdown kept it (focus ring, highlighted text, keys still typed into it). Hand the focus
    to the window instead whenever such a spot is clicked (once per window).
    """
    if getattr(window, "_combo_click_away_bound", False):
        return
    window._combo_click_away_bound = True

    def _on_press(event) -> None:
        try:
            focused = window.focus_get()
        except (tk.TclError, KeyError):
            return
        if (
            isinstance(focused, (ttk.Combobox, FlatSelector))
            and event.widget is not focused
            and not _takes_focus_on_click(event.widget)
        ):
            window.focus_set()

    window.bind("<ButtonPress-1>", _on_press, add="+")


class FlatSelector(tk.Frame):
    """
    Lightweight flat selector (~1 ms vs ~26 ms for Win32 ttk.Combobox) supporting both
    readonly dropdowns and editable Entry + dropdown chevron mode, backed by `FlatDropdownMenu`.
    Exposes Combobox-compatible `.get()`, `.set()`, `["values"]`, and `<<ComboboxSelected>>`.
    """

    def __init__(
        self,
        master: tk.Misc,
        *,
        values: list[str] | tuple[str, ...] = (),
        editable: bool = False,
        font=("Segoe UI", 9),
        state: str | None = None,
    ) -> None:
        super().__init__(
            master,
            bg=C_BG_CARD,
            bd=0,
            relief="flat",
            highlightthickness=1,
            highlightbackground=C_BORDER,
            highlightcolor=C_BORDER_FOCUS,
            cursor="xterm" if editable else "hand2",
            takefocus=0 if editable else 1,
        )
        self._editable = editable
        self._font = font
        self._state = state or ("normal" if editable else "readonly")
        self._values: tuple[str, ...] = tuple(str(v) for v in values)
        self._var = tk.StringVar(self)
        self._pressed = False
        self._hovered = False
        self._error_active = False
        self._error_job: str | None = None

        root_win = self.winfo_toplevel()
        _release_combobox_focus_on_click_away(root_win)
        tk_root = self._root()
        chev_host = root_win if hasattr(root_win, "_img_chevron_normal") else tk_root
        self._chev_norm = getattr(chev_host, "_img_chevron_normal", None)
        self._chev_hover = getattr(chev_host, "_img_chevron_hover", None) or self._chev_norm
        self._chev_active = getattr(chev_host, "_img_chevron_active", None) or self._chev_norm

        if editable:
            self.entry: tk.Entry | None = tk.Entry(
                self,
                textvariable=self._var,
                font=font,
                bg=C_BG_CARD,
                fg=C_TEXT_PRIMARY,
                relief="flat",
                bd=0,
                highlightthickness=0,
                insertbackground=C_TEXT_PRIMARY,
                width=10,
            )
            self.entry.pack(side="left", fill="x", expand=True, padx=(6, 2), pady=2)
            self.label: tk.Label | None = None
        else:
            self.entry = None
            self.label = tk.Label(
                self,
                textvariable=self._var,
                font=font,
                bg=C_BG_CARD,
                fg=C_TEXT_PRIMARY,
                anchor="w",
                padx=8,
                pady=2,
                cursor="hand2",
                width=1,
            )
            self.label.pack(side="left", fill="x", expand=True)

        chev_opts: dict[str, object] = {
            "bg": C_BG_CARD,
            "bd": 0,
            "padx": 3 if self._chev_norm is not None else 6,
            "cursor": "hand2",
        }
        if self._chev_norm is not None:
            chev_opts["image"] = self._chev_norm
        else:
            chev_opts["text"] = "▾"
            chev_opts["font"] = ("Segoe UI", 10)
            chev_opts["fg"] = C_TEXT_SECONDARY
        self.chevron = tk.Label(self, **chev_opts)
        self.chevron.pack(side="right", fill="y", padx=(0, 2))

        if editable:
            assert self.entry is not None
            self.chevron.bind("<Button-1>", self._on_open_click)
            self.bind("<Button-1>", lambda _e: self.entry.focus_set())
            self.entry.bind("<FocusIn>", lambda _e: self._sync_chrome(), add="+")
            self.entry.bind("<FocusOut>", lambda _e: self._sync_chrome(), add="+")
            self.entry.bind("<KeyRelease>", self._on_entry_key_edit, add="+")
            parts: tuple[tk.Widget, ...] = (self, self.entry, self.chevron)
        else:
            assert self.label is not None
            for w in (self, self.label, self.chevron):
                w.bind("<Button-1>", self._on_open_click)
            self.bind("<space>", self._on_open_click)
            self.bind("<Return>", self._on_open_click)
            self.bind("<Down>", lambda _e: self._step(1))
            self.bind("<Up>", lambda _e: self._step(-1))
            self.bind("<FocusIn>", lambda _e: self._sync_chrome(), add="+")
            self.bind("<FocusOut>", lambda _e: self._sync_chrome(), add="+")
            parts = (self, self.label, self.chevron)

        self.bind("<<ComboboxSelected>>", lambda _e: self.set_error(False), add="+")
        for w in parts:
            w.bind("<Enter>", self._on_hover_enter, add="+")
            w.bind("<Leave>", self._on_hover_leave, add="+")

    def _on_entry_key_edit(self, event=None) -> None:
        if event is not None and event.keysym in ("Return", "KP_Enter", "Tab", "Shift_L", "Shift_R"):
            return
        if self._error_active:
            self.set_error(False)

    def set_error(self, active: bool = True, *, auto_clear_ms: int = 0) -> None:
        if self._error_job is not None:
            try:
                self.after_cancel(self._error_job)
            except tk.TclError:
                pass
            self._error_job = None
        self._error_active = bool(active)
        if active and auto_clear_ms > 0:
            try:
                self._error_job = self.after(auto_clear_ms, lambda: self.set_error(False))
            except tk.TclError:
                pass
        self._sync_chrome()

    def _has_focus(self) -> bool:
        try:
            focused = self.focus_get()
        except (tk.TclError, KeyError):
            return False
        return focused is self or (self.entry is not None and focused is self.entry)

    def _sync_chrome(self) -> None:
        disabled = self._state == "disabled"
        focused = (self._has_focus() or self._pressed) and not disabled
        if self._error_active and not disabled:
            border = C_DANGER
            highlight_col = C_DANGER
        else:
            border = C_BORDER if disabled else (
                C_BORDER_FOCUS if focused else (C_BORDER_HOVER if self._hovered else C_BORDER)
            )
            highlight_col = C_BORDER_FOCUS
        bg = C_SURFACE_MUTED if disabled else C_BG_CARD
        fg = C_TEXT_MUTED if disabled else C_TEXT_PRIMARY
        cursor = "arrow" if disabled else ("xterm" if self._editable else "hand2")
        takefocus = 0 if (disabled or self._editable) else 1
        try:
            self.configure(
                bg=bg,
                highlightbackground=border,
                highlightcolor=highlight_col,
                cursor=cursor,
                takefocus=takefocus,
            )
            if self.label is not None:
                self.label.configure(bg=bg, fg=fg, cursor="arrow" if disabled else "hand2")
            if self.entry is not None:
                self.entry.configure(
                    state="disabled" if disabled else "normal",
                    disabledbackground=C_SURFACE_MUTED,
                    disabledforeground=C_TEXT_MUTED,
                    bg=bg,
                    fg=fg,
                )
            self.chevron.configure(bg=bg, cursor="arrow" if disabled else "hand2")
            if self._chev_norm is not None:
                img = self._chev_active if focused else (
                    self._chev_hover if (self._hovered and not disabled) else self._chev_norm
                )
                self.chevron.configure(image=img)
        except tk.TclError:
            pass

    def _set_pressed(self, pressed: bool) -> None:
        self._pressed = pressed
        self._sync_chrome()

    def _on_hover_enter(self, _e=None) -> None:
        self._hovered = True
        self._sync_chrome()

    def _on_hover_leave(self, _e=None) -> None:
        self._hovered = False
        self._sync_chrome()

    def ensure_dropdown(self) -> FlatDropdownMenu:
        """Return the shared `FlatDropdownMenu` for this selector's top-level window."""
        root_win = self.winfo_toplevel()
        dropdown_menu = getattr(root_win, "_flat_dropdown_menu", None)
        if dropdown_menu is None or not dropdown_menu.winfo_exists():
            dropdown_menu = FlatDropdownMenu(root_win)
            setattr(root_win, "_flat_dropdown_menu", dropdown_menu)
        return dropdown_menu

    def _on_open_click(self, _e=None) -> str:
        if self._state == "disabled":
            return "break"
        self.ensure_dropdown().popup_for_combobox(self)
        return "break"

    def _step(self, delta: int) -> str:
        if self._state == "disabled" or not self._values:
            return "break"
        cur = self.get()
        idx = self._values.index(cur) if cur in self._values else 0
        nxt = max(0, min(len(self._values) - 1, idx + delta))
        if nxt != idx or self._values[nxt] != cur:
            self.set(self._values[nxt])
            self.event_generate("<<ComboboxSelected>>")
        return "break"

    def current(self, newindex: int | None = None) -> int | None:
        """Get the active item index (or `-1`) or select `self._values[newindex]`."""
        if newindex is None:
            cur = self.get()
            try:
                return self._values.index(cur)
            except ValueError:
                return -1
        if 0 <= newindex < len(self._values):
            self.set(self._values[newindex])
        return None

    def state(self, statespec=None) -> tuple[str, ...]:
        """Return ttk.Combobox-compatible state flags (`pressed`, `disabled`, `readonly`, `focus`)."""
        flags = []
        if self._pressed:
            flags.append("pressed")
        if self._state == "disabled":
            flags.append("disabled")
        elif not self._editable:
            flags.append("readonly")
        if self._has_focus():
            flags.append("focus")
        return tuple(flags)

    def selection_range(self, _start, _end) -> None:
        if self.entry is not None:
            self.entry.selection_range(_start, _end)

    def selection_clear(self) -> None:
        if self.entry is not None:
            self.entry.selection_clear()

    def selection_present(self) -> bool:
        return bool(self.entry.selection_present()) if self.entry is not None else False

    def get(self) -> str:
        return self._var.get()

    def set(self, value: str) -> None:
        self._var.set(str(value))

    def cget(self, key: str):
        if key == "values":
            return self._values
        if key == "state":
            return self._state
        if key == "font":
            return self._font
        return super().cget(key)

    def __getitem__(self, key: str):
        return self.cget(key)

    def configure(self, cnf=None, **kw):
        merged = dict(cnf) if isinstance(cnf, dict) else {}
        merged.update(kw)
        if "values" in merged:
            self._values = tuple(str(v) for v in merged.pop("values"))
        if "state" in merged:
            self._state = str(merged.pop("state"))
            self._sync_chrome()
        if "font" in merged:
            self._font = merged.pop("font")
            if self.label is not None:
                self.label.configure(font=self._font)
            if self.entry is not None:
                self.entry.configure(font=self._font)
        if merged:
            return super().configure(merged)
        return None

    config = configure

    def bind(self, sequence=None, func=None, add=None):
        if self.entry is not None and sequence in ("<Return>", "<KP_Enter>", "<FocusOut>", "<Escape>"):
            return self.entry.bind(sequence, func, add)
        return super().bind(sequence, func, add)

    def focus_set(self) -> None:
        if self.entry is not None:
            self.entry.focus_set()
        else:
            super().focus_set()


class FlatPopupMenu(_BaseFlatPopup):
    """
    Modern flat popup menu with crisp 16px icons, soft translucent disabled icons
    (avoiding Win32's stippled disabled effect), aligned shortcuts, and cascade submenus.
    Exposes `tk.Menu`-compatible inspection/configuration methods (`index`, `type`,
    `entrycget`, `entryconfigure`, `add_command`, `add_cascade`, `add_separator`,
    `add_radiobutton`, `delete`).
    """

    def __init__(self, master: tk.Misc, postcommand=None) -> None:
        super().__init__(master, padx=3, pady=4)
        self._root_win = master.winfo_toplevel()
        self._postcommand = postcommand
        self._entries: list[dict[str, object]] = []
        self._active_child: FlatPopupMenu | None = None
        self._active_cascade_idx: int | None = None
        self._hovered_idx: int | None = None
        self._row_painters: dict[int, Callable[[bool], None]] = {}
        self._row_widgets: dict[int, tk.Widget] = {}
        self._parent_menu: FlatPopupMenu | None = None
        self._root_closer: Callable[[], None] | None = None
        self._standalone_anchor: tk.Widget | None = None
        self._standalone_bound: bool = False
        self._focus_check_job: str | None = None

        self.bind("<Escape>", lambda _e: self._close_tree())
        self.bind("<Down>", lambda _e: self._move_hover(1))
        self.bind("<Up>", lambda _e: self._move_hover(-1))
        self.bind("<Return>", lambda _e: self._activate_hovered())
        self.bind("<KP_Enter>", lambda _e: self._activate_hovered())
        self.bind("<space>", lambda _e: self._activate_hovered())
        self.bind("<Right>", lambda _e: self._open_hovered_cascade())
        self.bind("<Left>", lambda _e: self._close_to_parent())
        self.bind("<Leave>", self._on_popup_leave)
        self.bind("<Destroy>", self._on_destroy)
        self.container.bind("<Enter>", self._on_idle_area_enter)

    def _cancel_focus_check(self) -> None:
        if self._focus_check_job is not None:
            try:
                self.after_cancel(self._focus_check_job)
            except tk.TclError:
                pass
            self._focus_check_job = None

    def _on_destroy(self, event=None) -> None:
        if event is not None and event.widget is not self:
            return
        self._cancel_focus_check()

    def add_command(self, **opts) -> None:
        self._entries.append({"type": "command", "state": "normal", **opts})

    def add_cascade(self, **opts) -> None:
        self._entries.append({"type": "cascade", "state": "normal", **opts})

    def add_separator(self) -> None:
        self._entries.append({"type": "separator"})

    def delete(self, _start, _end=None) -> None:
        self._entries.clear()
        for child in self.container.winfo_children():
            child.destroy()

    def index(self, idx):
        if idx == "end":
            return len(self._entries) - 1 if self._entries else None
        if isinstance(idx, int):
            return idx if 0 <= idx < len(self._entries) else None
        for i, entry in enumerate(self._entries):
            if entry.get("label") == idx:
                return i
        return None

    def type(self, idx: int) -> str:
        return str(self._entries[idx]["type"])

    def _resolve_idx(self, idx_or_label) -> int:
        idx = self.index(idx_or_label)
        if idx is None:
            raise tk.TclError(f"bad menu entry index {idx_or_label!r}")
        return idx

    def entryconfigure(self, idx_or_label, **opts) -> None:
        idx = self._resolve_idx(idx_or_label)
        self._entries[idx].update(opts)

    def _clear_hover(self) -> None:
        prev = self._hovered_idx
        if prev is not None:
            self._hovered_idx = None
            painter = self._row_painters.get(prev)
            if painter is not None:
                painter(False)

    def _set_hover(self, idx: int) -> None:
        if self._hovered_idx == idx:
            return
        self._clear_hover()
        self._hovered_idx = idx
        painter = self._row_painters.get(idx)
        if painter is not None:
            painter(True)

    def _enabled_indices(self) -> list[int]:
        return [
            i
            for i, e in enumerate(self._entries)
            if e.get("type") != "separator" and e.get("state", "normal") == "normal"
        ]

    def _move_hover(self, delta: int) -> str:
        enabled = self._enabled_indices()
        if not enabled:
            return "break"
        self._close_child()
        if self._hovered_idx not in enabled:
            nxt = enabled[0] if delta >= 0 else enabled[-1]
        else:
            nxt = enabled[(enabled.index(self._hovered_idx) + delta) % len(enabled)]
        self._set_hover(nxt)
        return "break"

    def _open_cascade_at(self, idx: int) -> bool:
        if not (0 <= idx < len(self._entries)):
            return False
        entry = self._entries[idx]
        if entry.get("type") != "cascade":
            return False
        sub: FlatPopupMenu | None = entry.get("menu")  # type: ignore[assignment]
        row_w = self._row_widgets.get(idx)
        if sub is None or row_w is None:
            return False
        self._active_cascade_idx = idx
        self._active_child = sub
        sub._parent_menu = self
        sub._root_closer = self._root_closer
        row_w.update_idletasks()
        sx = row_w.winfo_rootx() + row_w.winfo_width() - 2
        sy = row_w.winfo_rooty() - 4
        sub.popup_at(sx, sy, flip_anchor_x=row_w.winfo_rootx() + 2)
        return True

    def _open_hovered_cascade(self) -> str:
        if self._hovered_idx is not None and self._open_cascade_at(self._hovered_idx):
            assert self._active_child is not None
            self._active_child._move_hover(1)
        return "break"

    def _close_to_parent(self) -> str:
        if self._parent_menu is not None:
            self._parent_menu._close_child()
        return "break"

    def _activate_hovered(self) -> str:
        if self._hovered_idx is None or not (0 <= self._hovered_idx < len(self._entries)):
            return "break"
        entry = self._entries[self._hovered_idx]
        if entry.get("state", "normal") != "normal":
            return "break"
        if entry.get("type") == "cascade":
            return self._open_hovered_cascade()
        cmd = entry.get("command")
        self._close_tree()
        if callable(cmd):
            self._root_win.after(1, cmd)
        return "break"

    def _on_idle_area_enter(self, _event=None) -> None:
        self._clear_hover()
        self._close_child()

    def _on_popup_leave(self, _event=None) -> None:
        if self._pointer_inside_widget(self):
            return
        if self._active_child is not None and self._pointer_inside_widget(self._active_child):
            return
        self._clear_hover()

    def _close_child(self) -> None:
        if self._active_child is not None:
            self._active_child.close()
            self._active_child = None
        self._active_cascade_idx = None

    def _close_tree(self) -> None:
        if self._root_closer is not None:
            self._root_closer()
        else:
            self.close()

    def _handle_popup_key(self, keysym: str) -> str | None:
        target = self
        while target._active_child is not None and target._active_child.winfo_ismapped():
            target = target._active_child
        if keysym == "Escape":
            target._close_tree()
            return "break"
        if keysym == "Down":
            return target._move_hover(1)
        if keysym == "Up":
            return target._move_hover(-1)
        if keysym in ("Return", "KP_Enter", "space"):
            return target._activate_hovered()
        if keysym == "Right":
            return target._open_hovered_cascade()
        if keysym == "Left":
            return target._close_to_parent()
        return None

    def close(self) -> None:
        self._cancel_focus_check()
        self._standalone_anchor = None
        self._unregister_active_popup()
        self._clear_hover()
        self._close_child()
        try:
            if self.winfo_exists() and self.winfo_ismapped():
                self.withdraw()
        except tk.TclError:
            pass

    def contains_widget(self, widget: tk.Misc | None) -> bool:
        if widget is None:
            return False
        w_str = str(widget)
        if widget is self or w_str.startswith(f"{self}."):
            return True
        if self._active_child is not None:
            return self._active_child.contains_widget(widget)
        return False

    def _rebuild_rows(self) -> None:
        self._hovered_idx = None
        self._row_painters.clear()
        self._row_widgets.clear()
        for child in self.container.winfo_children():
            child.destroy()

        for idx, entry in enumerate(self._entries):
            etype = entry["type"]
            if etype == "separator":
                sep_wrap = tk.Frame(self.container, bg=C_BG_CARD, pady=4)
                sep_wrap.pack(fill="x", padx=6)
                sep = tk.Frame(sep_wrap, bg=C_BORDER, height=1, bd=0)
                sep.pack(fill="x")
                sep_wrap.bind("<Enter>", self._on_idle_area_enter)
                sep.bind("<Enter>", self._on_idle_area_enter)
                continue

            enabled = entry.get("state", "normal") == "normal"
            label_text = str(entry.get("label", ""))
            accel_text = str(entry.get("accelerator", ""))
            is_cascade = etype == "cascade"

            fg = C_TEXT_PRIMARY if enabled else C_TEXT_DISABLED
            accel_fg = C_TEXT_MUTED if enabled else C_CHIP_HOVER
            row = tk.Frame(
                self.container,
                bg=C_BG_CARD,
                cursor="hand2" if enabled else "arrow",
            )
            row.pack(fill="x")
            self._row_widgets[idx] = row

            icon_box = tk.Frame(row, width=22, height=22, bg=C_BG_CARD)
            icon_box.pack(side="left", padx=(4, 2), pady=1)
            icon_box.pack_propagate(False)

            icon_img = entry.get("image") if enabled else (entry.get("disabled_image") or entry.get("image"))
            if icon_img:
                icon_lbl = tk.Label(icon_box, image=icon_img, bg=C_BG_CARD)
            else:
                icon_lbl = tk.Label(icon_box, text="", bg=C_BG_CARD)
            icon_lbl.place(relx=0.5, rely=0.5, anchor="center")

            lbl = tk.Label(
                row,
                text=label_text,
                font=FONT_UI_BODY,
                bg=C_BG_CARD,
                fg=fg,
                anchor="w",
                padx=4,
                pady=3,
            )
            lbl.pack(side="left", fill="x", expand=True)

            right_txt = "▸" if is_cascade else accel_text
            right_lbl = None
            if right_txt:
                right_lbl = tk.Label(
                    row,
                    text=right_txt,
                    font=FONT_UI_CAPTION if not is_cascade else FONT_UI_BODY,
                    bg=C_BG_CARD,
                    fg=accel_fg,
                    anchor="e",
                    padx=6,
                    pady=3,
                )
                right_lbl.pack(side="right", padx=(10, 2))

            row_parts: tuple[tk.Widget, ...] = (
                (row, icon_box, icon_lbl, lbl, right_lbl)
                if right_lbl is not None
                else (row, icon_box, icon_lbl, lbl)
            )

            def paint(active: bool, parts=row_parts, en=enabled, rt=right_lbl) -> None:
                if not en:
                    return
                bg_col = C_TREE_SEL_BG if active else C_BG_CARD
                fg_col = C_TREE_SEL_FG if active else C_TEXT_PRIMARY
                acc_col = C_TREE_SEL_FG if active else C_TEXT_MUTED
                r_w, ib_w, ic_w, tx_w = parts[:4]
                r_w.config(bg=bg_col)
                ib_w.config(bg=bg_col)
                ic_w.config(bg=bg_col)
                tx_w.config(bg=bg_col, fg=fg_col)
                if rt is not None:
                    rt.config(bg=bg_col, fg=acc_col)

            self._row_painters[idx] = paint

            def on_enter(_e, row_idx=idx, en=enabled, casc=is_cascade):
                if not en:
                    self._on_idle_area_enter()
                    return
                if self._active_cascade_idx is not None and self._active_cascade_idx != row_idx:
                    self._close_child()
                self._set_hover(row_idx)
                if casc:
                    self._open_cascade_at(row_idx)

            def on_leave(_e, row_idx=idx, row_w=row, en=enabled):
                if not en:
                    return
                if self._pointer_inside_widget(row_w):
                    return
                if (
                    self._active_cascade_idx == row_idx
                    and self._active_child is not None
                    and self._pointer_inside_widget(self._active_child)
                ):
                    return
                if self._hovered_idx == row_idx:
                    self._clear_hover()

            def on_click(_e, ent=entry, en=enabled, casc=is_cascade):
                if not en or casc:
                    return "break"
                cmd = ent.get("command")
                self._close_tree()
                if callable(cmd):
                    self._root_win.after(1, cmd)
                return "break"

            for part in row_parts:
                part.bind("<Enter>", on_enter)
                part.bind("<Leave>", on_leave)
                part.bind("<ButtonRelease-1>", on_click)

    def popup_at(
        self,
        x: int,
        y: int,
        *,
        flip_anchor_x: int | None = None,
        above_anchor_y: int | None = None,
    ) -> None:
        self._close_child()
        if callable(self._postcommand):
            self._postcommand()
        self._rebuild_rows()
        self._place_popup(
            x,
            y,
            min_width=180,
            flip_anchor_x=flip_anchor_x,
            above_anchor_y=above_anchor_y,
        )

    def _ensure_standalone_bindings(self) -> None:
        if self._standalone_bound:
            return
        self._standalone_bound = True
        self._root_win.bind("<ButtonPress-1>", self._on_standalone_root_click, add="+")
        self._root_win.bind("<ButtonPress-3>", self._on_standalone_root_click, add="+")
        self._root_win.bind("<Configure>", self._on_standalone_root_configure, add="+")
        self._root_win.bind("<FocusOut>", self._on_standalone_root_focus_out, add="+")

    def _on_standalone_root_click(self, event) -> None:
        if not self.winfo_ismapped():
            return
        w = event.widget
        if self.contains_widget(w):
            return
        anchor = self._standalone_anchor
        if anchor is not None and (w is anchor or str(w).startswith(f"{anchor}.")):
            return
        self.close()

    def _on_standalone_root_configure(self, event) -> None:
        if event.widget is self._root_win and self.winfo_ismapped():
            self.close()

    def _on_standalone_root_focus_out(self, _event) -> None:
        try:
            if not self.winfo_exists() or not self.winfo_ismapped():
                return
        except tk.TclError:
            return
        self._cancel_focus_check()
        try:
            self._focus_check_job = self.after(20, self._verify_standalone_focus)
        except tk.TclError:
            self._focus_check_job = None

    def _verify_standalone_focus(self) -> None:
        self._focus_check_job = None
        try:
            if not self.winfo_exists() or not self.winfo_ismapped():
                return
        except tk.TclError:
            return
        try:
            focused = self._root_win.focus_get()
        except (tk.TclError, KeyError):
            focused = None
        if focused is None or (
            focused.winfo_toplevel() is not self._root_win and not self.contains_widget(focused)
        ):
            self.close()

    def popup_for_widget(self, anchor: tk.Widget, *, prefer_above: bool = False) -> None:
        """Open this popup anchored to a button/widget with toggle and click-outside dismissal."""
        menu_bar = getattr(self._root_win, "_flat_menu_bar", None)
        if menu_bar is not None:
            menu_bar.close_all()
        dropdown = getattr(self._root_win, "_flat_dropdown_menu", None)
        if dropdown is not None:
            dropdown.close()

        if self.winfo_ismapped() and self._standalone_anchor is anchor:
            self.close()
            return

        self._ensure_standalone_bindings()
        self._standalone_anchor = anchor
        self._close_child()
        if callable(self._postcommand):
            self._postcommand()
        self._rebuild_rows()
        self.update_idletasks()

        ax = anchor.winfo_rootx()
        ay = anchor.winfo_rooty()
        ah = anchor.winfo_height()
        req_h = self.container.winfo_reqheight() + 2
        if prefer_above and ay - req_h - 4 >= 8:
            y = ay - req_h - 4
            above_y = None
        else:
            y = ay + ah + 2
            above_y = ay - 2
        self._place_popup(ax, y, min_width=190, above_anchor_y=above_y)


class FlatMenuBar(tk.Frame):
    """
    Clean Slate & Sky horizontal menu bar: plain text top-level labels (no icons) with
    native-like hover-switching when a menu is open, Alt+key mnemonics, and `FlatPopupMenu`
    dropdowns supporting crisp enabled/disabled icons.
    """

    def __init__(self, master: tk.Misc) -> None:
        super().__init__(master, bg=C_BG_CARD)
        self._bar = tk.Frame(self, bg=C_BG_CARD, padx=6, pady=1)
        self._bar.pack(fill="x")
        tk.Frame(self, bg=C_BORDER, height=1).pack(fill="x")

        self._items: list[tuple[str, tk.Label, FlatPopupMenu]] = []
        self._active_title: str | None = None
        self._hovered_title: str | None = None
        self._focus_check_job: str | None = None
        self._root_win = self.winfo_toplevel()
        setattr(self._root_win, "_flat_menu_bar", self)

        self._bar.bind("<Enter>", self._on_bar_enter)
        self.bind("<Destroy>", self._on_destroy)
        self._root_win.bind("<ButtonPress-1>", self._on_root_click, add="+")
        self._root_win.bind("<ButtonPress-3>", self._on_root_click, add="+")
        self._root_win.bind("<Configure>", self._on_root_configure, add="+")
        self._root_win.bind("<Escape>", lambda _e: self.close_all(), add="+")
        self._root_win.bind("<FocusOut>", self._on_root_focus_out, add="+")

    def _cancel_focus_check(self) -> None:
        if self._focus_check_job is not None:
            try:
                self.after_cancel(self._focus_check_job)
            except tk.TclError:
                pass
            self._focus_check_job = None

    def _on_destroy(self, event=None) -> None:
        if event is not None and event.widget is not self:
            return
        self._cancel_focus_check()

    def add_menu(self, title: str, postcommand=None) -> FlatPopupMenu:
        menu = FlatPopupMenu(self._root_win, postcommand=postcommand)
        menu._root_closer = self.close_all
        lbl = tk.Label(
            self._bar,
            text=title,
            font=("Segoe UI", 9),
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            padx=9,
            pady=4,
            underline=0,
            cursor="hand2",
        )
        lbl.pack(side="left", padx=(0, 1))
        self._items.append((title, lbl, menu))

        def on_enter(_e, t=title, w=lbl):
            if self._active_title is not None:
                if self._active_title != t:
                    self.open_menu(t)
            else:
                self._hovered_title = t
                for other_t, other_w, _m in self._items:
                    other_w.config(bg=C_TREE_HOVER_BG if other_t == t else C_BG_CARD, fg=C_TEXT_PRIMARY)

        def on_leave(_e, t=title, w=lbl):
            if self._active_title != t:
                if self._hovered_title == t:
                    self._hovered_title = None
                w.config(bg=C_BG_CARD, fg=C_TEXT_PRIMARY)

        def on_press(_e, t=title):
            if self._active_title == t:
                self.close_all()
            else:
                self.open_menu(t)
            return "break"

        lbl.bind("<Enter>", on_enter)
        lbl.bind("<Leave>", on_leave)
        lbl.bind("<ButtonPress-1>", on_press)

        ch = title[0].lower()
        for seq in (f"<Alt-{ch}>", f"<Alt-{ch.upper()}>"):
            self._root_win.bind(seq, lambda _e, t=title: (self.open_menu(t), "break")[1], add="+")
        return menu

    def open_menu(self, title: str) -> None:
        dropdown_menu = getattr(self._root_win, "_flat_dropdown_menu", None)
        if dropdown_menu is not None:
            dropdown_menu.close()
        active_popup = getattr(self._root_win, "_active_flat_popup", None)
        if active_popup is not None and not any(active_popup is m for _t, _l, m in self._items):
            try:
                active_popup.close()
            except Exception:
                pass
        target = next(((lbl, m) for t, lbl, m in self._items if t == title), None)
        if target is None:
            return
        self.close_all()
        lbl, menu = target
        self._active_title = title
        lbl.config(bg=C_SEL_BG, fg=C_SEL_FG)
        lbl.update_idletasks()
        menu.popup_at(lbl.winfo_rootx(), lbl.winfo_rooty() + lbl.winfo_height())

    def close_all(self) -> None:
        self._cancel_focus_check()
        if self._active_title is None and self._hovered_title is None:
            return
        self._active_title = None
        self._hovered_title = None
        try:
            if not self.winfo_exists():
                return
        except tk.TclError:
            return
        for _t, lbl, menu in self._items:
            try:
                if lbl.winfo_exists():
                    lbl.config(bg=C_BG_CARD, fg=C_TEXT_PRIMARY)
                if menu.winfo_exists():
                    menu.close()
            except tk.TclError:
                pass

    def _on_bar_enter(self, _event=None) -> None:
        if self._active_title is None and self._hovered_title is not None:
            self._hovered_title = None
            for _t, lbl, _m in self._items:
                lbl.config(bg=C_BG_CARD, fg=C_TEXT_PRIMARY)

    def _on_root_configure(self, event) -> None:
        if event.widget is self._root_win:
            self.close_all()

    def _on_root_click(self, event) -> None:
        if self._active_title is None:
            return
        w = event.widget
        if w is not None and any(w is lbl for _t, lbl, _m in self._items):
            return
        self.close_all()

    def _on_root_focus_out(self, _event) -> None:
        if self._active_title is None:
            return
        self._cancel_focus_check()
        try:
            self._focus_check_job = self.after(20, self._verify_focus)
        except tk.TclError:
            self._focus_check_job = None

    def _verify_focus(self) -> None:
        self._focus_check_job = None
        if self._active_title is None:
            return
        try:
            if not self.winfo_exists():
                return
            focused = self._root_win.focus_get()
        except (tk.TclError, KeyError):
            focused = None
        if focused is None:
            self.close_all()
            return
        for _t, _lbl, menu in self._items:
            if menu.contains_widget(focused):
                return
        if focused.winfo_toplevel() is not self._root_win:
            self.close_all()

