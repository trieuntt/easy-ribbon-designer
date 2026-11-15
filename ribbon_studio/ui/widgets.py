"""
Reusable Tkinter UI helpers and custom floating tooltip widget.
"""

from collections.abc import Callable
import tkinter as tk
from tkinter import font as tkfont, ttk

from ..config import (
    C_ACCENT,
    C_BG_CARD,
    C_BORDER,
    C_BTN_DISABLED_FG,
    C_BTN_NORMAL_ACTIVE,
    C_BTN_NORMAL_BG,
    C_BTN_NORMAL_FG,
    C_SEL_BG,
    C_SEL_FG,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_TEXT_SECONDARY,
)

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
BUTTON_FONT = ("Segoe UI", 9)
BUTTON_PADX = 12
BUTTON_PADY = 4
_BASE_ICON_SIZE = 16  # icon size at 100% display scaling
BUTTON_DISABLED_FG = {"primary": "#bfdbfe", "default": C_BTN_DISABLED_FG}


def _studio_button_height(widget) -> int:
    """Requested height of a standard studio button on this display (cached per interpreter)."""
    root = widget._root()
    height = getattr(root, "_studio_button_height", None)
    if height is None:
        probe = create_studio_button(widget, "Ag")
        height = probe.winfo_reqheight()
        probe.destroy()
        root._studio_button_height = height
    return height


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


def create_studio_button(
    parent,
    text: str,
    command=None,
    *,
    tooltip: str | Callable[[], str] | None = None,
    variant: str = "default",
    **kwargs,
) -> tk.Button:
    """
    Build a flat, text-only studio button. Every button shares one size (BUTTON_PADX /
    BUTTON_PADY, a DPI-scaled content row) and one grey style (default / hover / disabled);
    the text is centred horizontally and vertically.
    """
    opts: dict[str, object] = {
        "text": text,
        "font": BUTTON_FONT,
        "bg": C_BTN_NORMAL_BG,
        "fg": C_BTN_NORMAL_FG,
        "activebackground": C_BTN_NORMAL_ACTIVE,
        "activeforeground": C_BTN_NORMAL_FG,
        "relief": "flat",
        "bd": 0,
        "padx": BUTTON_PADX,
        "pady": BUTTON_PADY,
        "cursor": "hand2",
        "command": command,
        # An invisible spacer image keeps one height for all buttons; "center" stacks it under
        # the text so the text stays exactly centred.
        "image": _height_spacer(parent),
        "compound": "center",
        "disabledforeground": C_BTN_DISABLED_FG,
        "anchor": "center",
        "justify": "center",
    }

    btn = tk.Button(parent, **opts)
    bind_hover(btn, C_BTN_NORMAL_BG, C_BTN_NORMAL_ACTIVE)
    if tooltip:
        attach_tooltip(btn, tooltip)
    return btn


def center_modal(window: tk.Toplevel, width: int, height: int, resizable: bool = False) -> None:
    """Center a modal Toplevel window on the screen and grab input focus."""
    scr_w = window.winfo_screenwidth()
    scr_h = window.winfo_screenheight()
    x = (scr_w - width) // 2
    y = (scr_h - height) // 2
    window.geometry(f"{width}x{height}+{x}+{y}")
    window.resizable(resizable, resizable)
    window.grab_set()


class SmartHoverTooltip:
    """Floating slate card tooltip providing instant situational awareness on hover."""

    def __init__(self, widget):
        self.widget = widget
        self.tip_window: tk.Toplevel | None = None
        self._after_id: str | None = None
        self._source: str | Callable[[], str] | None = None
        if hasattr(widget, "bind"):
            try:
                widget.bind(
                    "<Destroy>",
                    lambda e: self.hide() if e.widget is self.widget else None,
                    add="+",
                )
            except tk.TclError:
                pass

    def _cancel_timer(self) -> None:
        if self._after_id is not None:
            try:
                self.widget.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None

    def resolve_text(self) -> str:
        """Resolve static or dynamic tooltip text."""
        src = self._source
        if src is None:
            return ""
        try:
            value = src() if callable(src) else src
        except Exception:
            return ""
        return str(value or "").strip()

    def schedule(
        self,
        text_or_fn: str | Callable[[], str],
        delay_ms: int = 280,
        x: int | None = None,
        y: int | None = None,
    ) -> None:
        """Show tooltip after `delay_ms` (or immediately when `delay_ms <= 0`)."""
        self._source = text_or_fn
        self._cancel_timer()
        if delay_ms <= 0:
            self._show_scheduled(x, y)
            return
        try:
            self._after_id = self.widget.after(
                delay_ms, lambda: self._show_scheduled(x, y)
            )
        except tk.TclError:
            self._after_id = None

    def _show_scheduled(self, fallback_x: int | None, fallback_y: int | None) -> None:
        self._after_id = None
        try:
            if not self.widget.winfo_exists():
                return
        except tk.TclError:
            return

        text = self.resolve_text()
        if not text:
            return

        px: int | None = None
        py: int | None = None
        try:
            pt_x, pt_y = self.widget.winfo_pointerxy()
            if pt_x >= 0 and pt_y >= 0:
                px, py = pt_x, pt_y
        except tk.TclError:
            pass

        if fallback_x is not None and fallback_y is not None and (fallback_x > 0 or fallback_y > 0):
            px, py = fallback_x, fallback_y

        if px is None or py is None:
            try:
                px = self.widget.winfo_rootx() + 12
                py = self.widget.winfo_rooty() + max(12, self.widget.winfo_height() // 2)
            except tk.TclError:
                return

        self.show(text, px, py)

    def show(self, text: str, x: int, y: int) -> None:
        self.hide()
        if not text:
            return

        self.tip_window = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        try:
            tw.wm_attributes("-topmost", True)
        except Exception:
            pass

        frame = tk.Frame(
            tw,
            bg=C_BG_CARD,
            bd=0,
            relief="flat",
            highlightbackground=C_BORDER,
            highlightcolor=C_BORDER,
            highlightthickness=1,
            padx=10,
            pady=8,
        )
        frame.pack(fill="both", expand=True)

        lines = text.splitlines()
        header = lines[0] if lines else ""
        details = "\n".join(lines[1:]) if len(lines) > 1 else ""

        tk.Label(
            frame,
            text=header,
            font=("Segoe UI", 10, "bold"),
            bg=C_BG_CARD,
            fg=C_ACCENT,
            anchor="w",
        ).pack(anchor="w")

        if details:
            sep = tk.Frame(frame, bg=C_BORDER, height=1)
            sep.pack(fill="x", pady=4)
            tk.Label(
                frame,
                text=details,
                font=("Segoe UI", 9),
                bg=C_BG_CARD,
                fg=C_TEXT_SECONDARY,
                justify="left",
                anchor="w",
            ).pack(anchor="w")

        tw.update_idletasks()
        req_w = tw.winfo_reqwidth()
        req_h = tw.winfo_reqheight()
        scr_w = tw.winfo_screenwidth()
        scr_h = tw.winfo_screenheight()
        pos_x = x + 18
        pos_y = y + 12
        if pos_x + req_w + 8 > scr_w:
            pos_x = max(8, x - req_w - 12)
        if pos_y + req_h + 44 > scr_h:
            pos_y = max(8, y - req_h - 14)
        tw.geometry(f"+{pos_x}+{pos_y}")

    def hide(self) -> None:
        self._cancel_timer()
        if self.tip_window:
            self.tip_window.destroy()
            self.tip_window = None


def attach_tooltip(
    widget: tk.Misc,
    text_or_fn: str | Callable[[], str],
    delay_ms: int = 280,
) -> SmartHoverTooltip:
    """Attach a dedicated delayed SmartHoverTooltip card to a control without mutating status."""
    tip = SmartHoverTooltip(widget)
    tip._source = text_or_fn
    widget._hover_tooltip = tip  # type: ignore[attr-defined]
    widget.bind(
        "<Enter>",
        lambda e: tip.schedule(text_or_fn, delay_ms=delay_ms, x=e.x_root, y=e.y_root),
        add="+",
    )
    widget.bind("<Leave>", lambda _e: tip.hide(), add="+")
    widget.bind("<ButtonPress>", lambda _e: tip.hide(), add="+")
    return tip


class FlatDropdownMenu(tk.Toplevel):
    """
    Modern flat dropdown popup matching Slate & Sky-Blue light palette.
    Replaces native Win32 Combobox popdown listbox (which ignores custom hover/borders).
    """

    def __init__(self, master):
        super().__init__(master)
        self.withdraw()
        self.overrideredirect(True)
        try:
            self.attributes("-topmost", True)
        except Exception:
            pass
        self.configure(
            bg=C_BG_CARD,
            bd=0,
            relief="flat",
            highlightbackground=C_BORDER,
            highlightcolor=C_BORDER,
            highlightthickness=1,
        )
        self.container = tk.Frame(self, bg=C_BG_CARD, padx=3, pady=3)
        self.container.pack(fill="both", expand=True)
        self._items: list[tuple[str, tk.Widget]] = []
        self._active_combo: ttk.Combobox | None = None

        def _on_escape(_event):
            combo = self._active_combo
            self.close()
            if combo is not None:
                try:
                    combo.focus_set()
                except tk.TclError:
                    pass

        self.bind("<Escape>", _on_escape)
        self.bind("<FocusOut>", self._on_focus_out)
        master.bind("<Button-1>", self._on_master_click, add="+")
        master.bind("<Configure>", lambda _e: self.close(), add="+")

    def _on_focus_out(self, _event) -> None:
        self.after(10, self._check_focus)

    def _pointer_over_active_combo(self) -> bool:
        if self._active_combo is None:
            return False
        try:
            px, py = self.winfo_pointerxy()
            return self.winfo_containing(px, py) is self._active_combo
        except (tk.TclError, KeyError):
            return False

    def _check_focus(self) -> None:
        if not self.winfo_ismapped():
            return
        # Re-clicking owning combobox is handled as a toggle by its own click handler.
        if self._pointer_over_active_combo():
            return
        focused = self.focus_get()
        if focused is None or (
            focused is not self
            and focused is not self._active_combo
            and not str(focused).startswith(str(self))
        ):
            self.close()

    def _on_master_click(self, event) -> None:
        if not self.winfo_ismapped():
            return
        w = event.widget
        if (
            w is not self
            and w is not self._active_combo
            and not str(w).startswith(str(self))
        ):
            self.close()

    def close(self) -> None:
        if self._active_combo is not None:
            try:
                self._active_combo.state(["!pressed"])
            except tk.TclError:
                pass
        self._active_combo = None
        if self.winfo_ismapped():
            self.withdraw()

    def delete(self, _start, _end=None) -> None:
        for child in self.container.winfo_children():
            child.destroy()
        self._items.clear()

    def index(self, idx):
        if idx == "end":
            return len(self._items) - 1 if self._items else None
        return idx

    def add_separator(self) -> None:
        sep = tk.Frame(self.container, bg=C_BORDER, height=1, bd=0)
        sep.pack(fill="x", padx=6, pady=3)
        self._items.append(("separator", sep))

    def add_command(
        self,
        label: str = "",
        command=None,
        state: str = "normal",
        selected: bool = False,
    ) -> None:
        enabled = state == "normal"
        base_bg = "#eef6ff" if (enabled and selected) else C_BG_CARD
        base_fg = (
            C_SEL_FG
            if (enabled and selected)
            else (C_TEXT_PRIMARY if enabled else C_TEXT_MUTED)
        )
        font_spec = ("Segoe UI", 9, "bold") if (enabled and selected) else ("Segoe UI", 9)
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

        if enabled:
            def on_enter(_e, w=lbl):
                w.config(bg=C_SEL_BG, fg=C_SEL_FG)

            def on_leave(_e, w=lbl, bg=base_bg, fg=base_fg):
                w.config(bg=bg, fg=fg)

            def on_click(_e, cmd=command):
                self.close()
                if cmd:
                    self.master.after(1, cmd)
                return "break"

            lbl.bind("<Enter>", on_enter)
            lbl.bind("<Leave>", on_leave)
            lbl.bind("<ButtonRelease-1>", on_click)

        self._items.append(("command", lbl))

    def popup_for_combobox(self, combo: ttk.Combobox) -> None:
        if self.winfo_ismapped() and self._active_combo is combo:
            self.close()
            try:
                combo.focus_set()
            except tk.TclError:
                pass
            return

        self.close()
        self._active_combo = combo
        combo.state(["pressed"])
        self.delete(0, "end")
        values = list(combo["values"])
        cur_idx = combo.current()

        def _select_idx(idx: int):
            combo.current(idx)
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
        self._show_at(x, below_y, min_width=combo.winfo_width(), above_anchor_y=combo.winfo_rooty() - 2)

    def _show_at(
        self,
        x: int,
        y: int,
        min_width: int = 210,
        above_anchor_y: int | None = None,
    ) -> None:
        self.update_idletasks()
        content_w = self.container.winfo_reqwidth() + 2
        req_w = max(min_width, content_w)
        req_h = self.container.winfo_reqheight() + 2
        scr_w = self.winfo_screenwidth()
        scr_h = self.winfo_screenheight()

        if x + req_w > scr_w - 8:
            x = max(8, scr_w - req_w - 8)
        if y + req_h > scr_h - 40:
            anchor = above_anchor_y if above_anchor_y is not None else y
            y = max(8, anchor - req_h)

        self.geometry(f"{req_w}x{req_h}+{x}+{y}")
        self.deiconify()
        self.lift()
        self.focus_set()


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
            isinstance(focused, ttk.Combobox)
            and event.widget is not focused
            and not _takes_focus_on_click(event.widget)
        ):
            window.focus_set()

    window.bind("<ButtonPress-1>", _on_press, add="+")


def bind_flat_combobox(combo: ttk.Combobox) -> FlatDropdownMenu:
    """Attach a shared `FlatDropdownMenu` popup to a readonly `ttk.Combobox`."""
    root_win = combo.winfo_toplevel()
    dropdown_menu = getattr(root_win, "_flat_dropdown_menu", None)
    if dropdown_menu is None or not dropdown_menu.winfo_exists():
        dropdown_menu = FlatDropdownMenu(root_win)
        setattr(root_win, "_flat_dropdown_menu", dropdown_menu)

    combo.configure(cursor="hand2")
    _release_combobox_focus_on_click_away(root_win)
    # Leaving the dropdown also drops its text highlight (a readonly value is shown selected).
    combo.bind("<FocusOut>", lambda _e, cb=combo: cb.selection_clear(), add="+")

    def _on_click(_event, cb=combo, menu=dropdown_menu):
        if str(cb.cget("state")) == "disabled":
            return "break"
        menu.popup_for_combobox(cb)
        return "break"

    def _on_step(delta: int, cb=combo):
        if str(cb.cget("state")) == "disabled":
            return "break"
        vals = list(cb["values"])
        if vals:
            nxt = max(0, min(len(vals) - 1, cb.current() + delta))
            if nxt != cb.current():
                cb.current(nxt)
                cb.event_generate("<<ComboboxSelected>>")
        return "break"

    combo.bind("<Button-1>", _on_click)
    combo.bind("<space>", _on_click)
    combo.bind("<Down>", lambda _e: _on_step(1))
    combo.bind("<Up>", lambda _e: _on_step(-1))
    return dropdown_menu
