"""
Native Windows 11/10-styled tooltip engine and shared Win32 non-activating chrome helpers.

Uses a single shared, non-activating, click-through popup window per Tk root with:
- Explicit 64-bit safe `ctypes.wintypes` Win32 signatures (`argtypes`/`restype`)
- Win32 `WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT` + `SWP_FRAMECHANGED`
- Windows 11 DWM rounded corners (`DWMWCP_ROUNDSMALL`) + native border & elevation shadow
- Multi-monitor work-area clamping via `MonitorFromPoint` / `GetMonitorInfoW`
- Native hover delay (480ms), fast neighbor reshow (120ms), and auto-pop timeout (7s)
- Compact single-line (`Label` + optional muted `Shortcut`) and 2-line rich layouts
"""

from __future__ import annotations

from collections.abc import Callable
import ctypes
from ctypes import wintypes
import os
import time
import tkinter as tk

from ..config import C_BG_CARD, C_BORDER, C_TEXT_MUTED, C_TEXT_PRIMARY, C_TEXT_SECONDARY

INITIAL_DELAY_MS = 480
RESHOW_DELAY_MS = 120
RESHOW_WINDOW_S = 0.25
AUTO_HIDE_MS = 7000
MAX_WRAP_PX = 260

_FONT_BODY = ("Segoe UI", 9)
_FONT_TITLE = ("Segoe UI", 9, "bold")
_FONT_DETAIL = ("Segoe UI", 8)
_FONT_SHORTCUT = ("Segoe UI", 8)

_GWL_EXSTYLE = -20
_WS_EX_TRANSPARENT = 0x00000020
_WS_EX_TOOLWINDOW = 0x00000080
_WS_EX_NOACTIVATE = 0x08000000
_GA_ROOT = 2

_SWP_NOSIZE = 0x0001
_SWP_NOMOVE = 0x0002
_SWP_NOZORDER = 0x0004
_SWP_NOACTIVATE = 0x0010
_SWP_FRAMECHANGED = 0x0020
_MONITOR_DEFAULTTONEAREST = 2

_DWMWA_WINDOW_CORNER_PREFERENCE = 33
_DWMWA_BORDER_COLOR = 34
_DWMWCP_ROUNDSMALL = 3
# COLORREF is 0x00BBGGRR for #cbd5e1 (R=0xCB, G=0xD5, B=0xE1)
_DWM_BORDER_COLORREF = 0x00E1D5CB


class _MONITORINFO(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD),
        ("rcMonitor", wintypes.RECT),
        ("rcWork", wintypes.RECT),
        ("dwFlags", wintypes.DWORD),
    ]


_WIN32_INITIALIZED = False
_user32 = None
_dwmapi = None


def _init_win32_apis() -> tuple[object | None, object | None]:
    """Configure explicit 64-bit safe argtypes/restype once for Win32 popup/DWM helpers."""
    global _WIN32_INITIALIZED, _user32, _dwmapi
    if _WIN32_INITIALIZED:
        return _user32, _dwmapi
    _WIN32_INITIALIZED = True
    if os.name != "nt":
        return None, None
    try:
        u32 = ctypes.WinDLL("user32", use_last_error=True)
        u32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
        u32.GetAncestor.restype = wintypes.HWND
        u32.GetWindowLongW.argtypes = [wintypes.HWND, ctypes.c_int]
        u32.GetWindowLongW.restype = wintypes.LONG
        u32.SetWindowLongW.argtypes = [wintypes.HWND, ctypes.c_int, wintypes.LONG]
        u32.SetWindowLongW.restype = wintypes.LONG
        u32.SetWindowPos.argtypes = [
            wintypes.HWND,
            wintypes.HWND,
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_int,
            wintypes.UINT,
        ]
        u32.SetWindowPos.restype = wintypes.BOOL
        u32.MonitorFromPoint.argtypes = [wintypes.POINT, wintypes.DWORD]
        u32.MonitorFromPoint.restype = wintypes.HMONITOR
        u32.GetMonitorInfoW.argtypes = [wintypes.HMONITOR, ctypes.POINTER(_MONITORINFO)]
        u32.GetMonitorInfoW.restype = wintypes.BOOL
        _user32 = u32
    except Exception:
        _user32 = None

    try:
        dwm = ctypes.WinDLL("dwmapi", use_last_error=True)
        dwm.DwmSetWindowAttribute.argtypes = [
            wintypes.HWND,
            wintypes.DWORD,
            ctypes.c_void_p,
            wintypes.DWORD,
        ]
        dwm.DwmSetWindowAttribute.restype = ctypes.c_long
        _dwmapi = dwm
    except Exception:
        _dwmapi = None
    return _user32, _dwmapi


def resolve_win32_top_hwnd(tw: tk.Toplevel) -> int:
    """Return the actual Win32 top-level HWND owning a Tk Toplevel (not its TkChild frame)."""
    if os.name != "nt":
        return 0
    try:
        child_hwnd = int(tw.winfo_id())
    except tk.TclError:
        return 0
    if not child_hwnd:
        return 0
    u32, _dwm = _init_win32_apis()
    if u32 is None:
        return child_hwnd
    try:
        top_hwnd = int(u32.GetAncestor(child_hwnd, _GA_ROOT))
        return top_hwnd or child_hwnd
    except Exception:
        return child_hwnd


def apply_win32_popup_chrome(tw: tk.Toplevel, *, click_through: bool = False) -> bool:
    """
    Apply non-activating Win32 extended styles (`WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW`,
    plus `WS_EX_TRANSPARENT` when `click_through=True`) and Windows 11 DWM small rounded
    corners + border to the real top-level HWND of `tw`.

    Never mutates the shared `"TkTopLevel"` window class style globally.
    Returns True when Windows 11 DWM rounded corners succeeded.
    """
    if os.name != "nt":
        return False
    u32, dwm = _init_win32_apis()
    if u32 is None:
        return False
    hwnd = resolve_win32_top_hwnd(tw)
    if not hwnd:
        return False

    try:
        ex_style = int(u32.GetWindowLongW(hwnd, _GWL_EXSTYLE))
        flags = _WS_EX_NOACTIVATE | _WS_EX_TOOLWINDOW
        if click_through:
            flags |= _WS_EX_TRANSPARENT
        if (ex_style & flags) != flags:
            u32.SetWindowLongW(hwnd, _GWL_EXSTYLE, ex_style | flags)
            u32.SetWindowPos(
                hwnd,
                0,
                0,
                0,
                0,
                0,
                _SWP_NOMOVE | _SWP_NOSIZE | _SWP_NOZORDER | _SWP_NOACTIVATE | _SWP_FRAMECHANGED,
            )
    except Exception:
        return False

    if dwm is None:
        return False
    try:
        pref = ctypes.c_int(_DWMWCP_ROUNDSMALL)
        hr = int(
            dwm.DwmSetWindowAttribute(
                hwnd,
                _DWMWA_WINDOW_CORNER_PREFERENCE,
                ctypes.byref(pref),
                ctypes.sizeof(pref),
            )
        )
        if hr == 0:
            border = ctypes.c_uint32(_DWM_BORDER_COLORREF)
            dwm.DwmSetWindowAttribute(
                hwnd,
                _DWMWA_BORDER_COLOR,
                ctypes.byref(border),
                ctypes.sizeof(border),
            )
            return True
    except Exception:
        pass
    return False


def get_monitor_work_area(widget: tk.Misc, x: int, y: int) -> tuple[int, int, int, int]:
    """
    Return `(left, top, right, bottom)` usable work area for the monitor containing `(x, y)`.
    Properly handles secondary monitors with negative or offset coordinates on Windows.
    """
    if os.name == "nt":
        u32, _dwm = _init_win32_apis()
        if u32 is not None:
            try:
                pt = wintypes.POINT(int(x), int(y))
                hmon = u32.MonitorFromPoint(pt, _MONITOR_DEFAULTTONEAREST)
                if hmon:
                    info = _MONITORINFO()
                    info.cbSize = ctypes.sizeof(_MONITORINFO)
                    if u32.GetMonitorInfoW(hmon, ctypes.byref(info)):
                        rc = info.rcWork
                        if rc.right > rc.left and rc.bottom > rc.top:
                            return int(rc.left), int(rc.top), int(rc.right), int(rc.bottom)
            except Exception:
                pass
    try:
        return 0, 0, int(widget.winfo_screenwidth()), int(widget.winfo_screenheight()) - 40
    except tk.TclError:
        return 0, 0, 1920, 1040


def _parse_tooltip_payload(
    raw: str | tuple[str, str] | None,
    *,
    shortcut: str = "",
    detail: str = "",
) -> tuple[str, str, str]:
    """Normalize static/callable tooltip input into `(title, shortcut, detail)`."""
    if raw is None:
        return "", "", ""
    if isinstance(raw, tuple):
        title = str(raw[0] or "").strip()
        extra = str(raw[1] or "").strip() if len(raw) > 1 else ""
        return title, shortcut.strip(), (detail.strip() or extra)
    text = str(raw or "").strip()
    if not text:
        return "", "", ""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    if not lines:
        return "", "", ""
    title = lines[0]
    body = detail.strip() or ("\n".join(lines[1:]) if len(lines) > 1 else "")
    return title, shortcut.strip(), body


class _TooltipController:
    """Singleton per-Tk-root controller managing a single native tooltip window."""

    def __init__(self, root: tk.Misc) -> None:
        self._root = root
        self._win: tk.Toplevel | None = None
        self._frame: tk.Frame | None = None
        self._lbl_title: tk.Label | None = None
        self._lbl_shortcut: tk.Label | None = None
        self._lbl_detail: tk.Label | None = None
        self._dwm_rounded: bool = False

        self._show_job: str | None = None
        self._hide_job: str | None = None
        self._owner: object | None = None
        self._last_hidden_at: float = 0.0

        for seq in ("<ButtonPress>", "<MouseWheel>", "<KeyPress>", "<Configure>", "<FocusOut>"):
            try:
                root.bind(seq, self._on_root_dismiss, add="+")
            except tk.TclError:
                pass
        try:
            root.bind("<Destroy>", self._on_root_destroy, add="+")
        except tk.TclError:
            pass

    def _on_root_dismiss(self, event=None) -> None:
        if event is not None and event.type == tk.EventType.Configure and event.widget is not self._root:
            return
        self.hide()

    def _on_root_destroy(self, event=None) -> None:
        if event is not None and event.widget is not self._root:
            return
        self._cancel_jobs()
        self._win = None

    def _cancel_jobs(self) -> None:
        for attr in ("_show_job", "_hide_job"):
            job = getattr(self, attr, None)
            if job is not None:
                try:
                    self._root.after_cancel(job)
                except tk.TclError:
                    pass
                setattr(self, attr, None)

    def _ensure_window(self) -> tk.Toplevel | None:
        if self._win is not None:
            try:
                if self._win.winfo_exists():
                    return self._win
            except tk.TclError:
                self._win = None

        try:
            if not self._root.winfo_exists():
                return None
        except tk.TclError:
            return None

        tw = tk.Toplevel(self._root)
        tw.withdraw()
        tw.wm_overrideredirect(True)
        try:
            tw.wm_attributes("-topmost", True)
        except tk.TclError:
            pass
        tw.configure(bg=C_BG_CARD)

        frame = tk.Frame(
            tw,
            bg=C_BG_CARD,
            bd=0,
            relief="flat",
            highlightbackground=C_BORDER,
            highlightcolor=C_BORDER,
            highlightthickness=1,
            padx=7,
            pady=3,
        )
        frame.pack(fill="both", expand=True)

        row_top = tk.Frame(frame, bg=C_BG_CARD)
        row_top.pack(fill="x")

        lbl_title = tk.Label(
            row_top,
            text="",
            font=_FONT_BODY,
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            anchor="w",
            justify="left",
            padx=0,
            pady=0,
            wraplength=MAX_WRAP_PX,
        )
        lbl_title.pack(side="left", anchor="w")

        lbl_shortcut = tk.Label(
            row_top,
            text="",
            font=_FONT_SHORTCUT,
            bg=C_BG_CARD,
            fg=C_TEXT_MUTED,
            anchor="e",
            padx=0,
            pady=0,
        )

        lbl_detail = tk.Label(
            frame,
            text="",
            font=_FONT_DETAIL,
            bg=C_BG_CARD,
            fg=C_TEXT_SECONDARY,
            anchor="w",
            justify="left",
            padx=0,
            pady=0,
            wraplength=MAX_WRAP_PX,
        )

        tw.update_idletasks()
        self._dwm_rounded = apply_win32_popup_chrome(tw, click_through=True)
        if self._dwm_rounded:
            frame.configure(highlightthickness=0)

        self._win = tw
        self._frame = frame
        self._lbl_title = lbl_title
        self._lbl_shortcut = lbl_shortcut
        self._lbl_detail = lbl_detail
        return tw

    def is_visible(self) -> bool:
        try:
            return self._win is not None and self._win.winfo_exists() and bool(self._win.winfo_ismapped())
        except tk.TclError:
            return False

    def current_text(self) -> tuple[str, str, str]:
        if not self.is_visible():
            return "", "", ""
        assert self._lbl_title is not None and self._lbl_shortcut is not None and self._lbl_detail is not None
        t = str(self._lbl_title.cget("text"))
        s = str(self._lbl_shortcut.cget("text")) if self._lbl_shortcut.winfo_manager() else ""
        d = str(self._lbl_detail.cget("text")) if self._lbl_detail.winfo_manager() else ""
        return t, s, d

    def schedule(
        self,
        owner: object,
        resolver: Callable[[], tuple[str, str, str]],
        *,
        anchor: tk.Widget | None = None,
        x: int | None = None,
        y: int | None = None,
        delay_ms: int | None = None,
    ) -> None:
        self._cancel_jobs()
        self._owner = owner
        if delay_ms is None:
            recently_shown = (time.monotonic() - self._last_hidden_at) <= RESHOW_WINDOW_S
            delay = RESHOW_DELAY_MS if (self.is_visible() or recently_shown) else INITIAL_DELAY_MS
        else:
            delay = max(0, int(delay_ms))

        if delay <= 0:
            self._commit_show(owner, resolver, anchor=anchor, x=x, y=y)
            return
        try:
            self._show_job = self._root.after(
                delay,
                lambda: self._commit_show(owner, resolver, anchor=anchor, x=x, y=y),
            )
        except tk.TclError:
            self._show_job = None

    def _commit_show(
        self,
        owner: object,
        resolver: Callable[[], tuple[str, str, str]],
        *,
        anchor: tk.Widget | None = None,
        x: int | None = None,
        y: int | None = None,
    ) -> None:
        self._show_job = None
        if self._owner is not owner:
            return
        if anchor is not None:
            try:
                if not anchor.winfo_exists() or not anchor.winfo_ismapped():
                    return
            except tk.TclError:
                return

        try:
            title, shortcut, detail = resolver()
        except Exception:
            return
        if not title:
            self.hide(owner=owner)
            return

        tw = self._ensure_window()
        if tw is None:
            return
        assert (
            self._frame is not None
            and self._lbl_title is not None
            and self._lbl_shortcut is not None
            and self._lbl_detail is not None
        )

        is_rich = bool(detail)
        self._frame.configure(padx=8 if is_rich else 7, pady=5 if is_rich else 3)
        self._lbl_title.configure(
            text=title,
            font=_FONT_TITLE if is_rich else _FONT_BODY,
        )

        if shortcut:
            self._lbl_shortcut.configure(text=shortcut)
            if not self._lbl_shortcut.winfo_manager():
                self._lbl_shortcut.pack(side="left", padx=(8, 0), anchor="e")
        elif self._lbl_shortcut.winfo_manager():
            self._lbl_shortcut.pack_forget()

        if detail:
            self._lbl_detail.configure(text=detail)
            if not self._lbl_detail.winfo_manager():
                self._lbl_detail.pack(anchor="w", pady=(2, 0))
        elif self._lbl_detail.winfo_manager():
            self._lbl_detail.pack_forget()

        tw.update_idletasks()
        req_w = tw.winfo_reqwidth()
        req_h = tw.winfo_reqheight()

        if anchor is not None:
            try:
                ax = anchor.winfo_rootx()
                ay = anchor.winfo_rooty()
                aw = anchor.winfo_width()
                ah = anchor.winfo_height()
            except tk.TclError:
                return
            mon_l, mon_t, mon_r, mon_b = get_monitor_work_area(tw, ax + aw // 2, ay + ah // 2)
            pos_x = ax + max(0, (aw - req_w) // 2)
            pos_y = ay + ah + 6
            if pos_y + req_h + 6 > mon_b:
                pos_y = max(mon_t + 6, ay - req_h - 6)
        else:
            px, py = x, y
            if px is None or py is None:
                try:
                    px, py = self._root.winfo_pointerxy()
                except tk.TclError:
                    return
            mon_l, mon_t, mon_r, mon_b = get_monitor_work_area(tw, px, py)
            pos_x = px + 12
            pos_y = py + 18
            if pos_y + req_h + 6 > mon_b:
                pos_y = max(mon_t + 6, py - req_h - 12)

        if pos_x + req_w + 6 > mon_r:
            pos_x = mon_r - req_w - 6
        pos_x = max(mon_l + 6, pos_x)
        pos_y = max(mon_t + 6, pos_y)

        tw.geometry(f"+{pos_x}+{pos_y}")
        tw.deiconify()
        try:
            tw.lift()
        except tk.TclError:
            pass

        try:
            self._hide_job = self._root.after(AUTO_HIDE_MS, lambda: self.hide(owner=owner))
        except tk.TclError:
            self._hide_job = None

    def hide(self, *, owner: object | None = None) -> None:
        if owner is not None and self._owner is not owner:
            return
        self._cancel_jobs()
        self._owner = None
        if self._win is not None:
            try:
                if self._win.winfo_exists() and self._win.winfo_ismapped():
                    self._win.withdraw()
                    self._last_hidden_at = time.monotonic()
            except tk.TclError:
                pass


def _get_controller(widget: tk.Misc, *, create: bool = True) -> _TooltipController | None:
    try:
        root = widget.winfo_toplevel()
    except tk.TclError:
        return None
    ctrl = getattr(root, "_native_tooltip_ctrl", None)
    if ctrl is None and create:
        ctrl = _TooltipController(root)
        setattr(root, "_native_tooltip_ctrl", ctrl)
    return ctrl


def hide_active_tooltip(widget: tk.Misc) -> None:
    """Immediately hide whichever native tooltip is currently active for `widget`'s window."""
    ctrl = _get_controller(widget, create=False)
    if ctrl is not None:
        ctrl.hide()


class NativeTooltip:
    """Dynamic hover tooltip handle for composite surfaces (Ribbon Canvas, Inspector fields)."""

    def __init__(self, widget: tk.Misc) -> None:
        self.widget = widget
        if hasattr(widget, "bind"):
            try:
                widget.bind(
                    "<Destroy>",
                    lambda e: self.hide() if e.widget is self.widget else None,
                    add="+",
                )
            except tk.TclError:
                pass

    def schedule(
        self,
        text_or_fn: str | tuple[str, str] | Callable[[], str | tuple[str, str]],
        *,
        shortcut: str = "",
        detail: str = "",
        delay_ms: int | None = None,
        x: int | None = None,
        y: int | None = None,
        anchor: tk.Widget | None = None,
    ) -> None:
        ctrl = _get_controller(self.widget, create=True)
        if ctrl is None:
            return

        def _resolve() -> tuple[str, str, str]:
            raw = text_or_fn() if callable(text_or_fn) else text_or_fn
            return _parse_tooltip_payload(raw, shortcut=shortcut, detail=detail)

        ctrl.schedule(
            self,
            _resolve,
            anchor=anchor,
            x=x,
            y=y,
            delay_ms=delay_ms,
        )

    def hide(self) -> None:
        ctrl = _get_controller(self.widget, create=False)
        if ctrl is not None:
            ctrl.hide(owner=self)


def attach_tooltip(
    widget: tk.Widget,
    text_or_fn: str | tuple[str, str] | Callable[[], str | tuple[str, str]],
    *,
    shortcut: str = "",
    detail: str = "",
    delay_ms: int | None = None,
) -> NativeTooltip:
    """Attach a compact native Windows tooltip anchored cleanly to `widget`."""
    tip = NativeTooltip(widget)
    widget._native_tooltip = tip  # type: ignore[attr-defined]
    widget.bind(
        "<Enter>",
        lambda _e: tip.schedule(
            text_or_fn,
            shortcut=shortcut,
            detail=detail,
            delay_ms=delay_ms,
            anchor=widget,
        ),
        add="+",
    )
    widget.bind("<Leave>", lambda _e: tip.hide(), add="+")
    widget.bind("<ButtonPress>", lambda _e: tip.hide(), add="+")
    return tip
