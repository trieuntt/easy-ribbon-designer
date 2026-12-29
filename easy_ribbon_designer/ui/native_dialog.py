"""
Win32 Native Modal Input & Choice Dialogs (`ask_text_win32`, `ask_choice_win32`).

Builds an in-memory `DLGTEMPLATEEX` and runs Windows' real `DialogBoxIndirectParamW`
with ComCtl32 v6 controls (`STATIC`, `EDIT`, `COMBOBOX`, `BUTTON`) so both input and
selection dialogs match native Windows dialogs 1-for-1: smooth button hover transitions,
native `Tab`/`DM_SETDEFID` default-button outline movement, inherited app title-bar icon,
exact native control heights (21px Edit/Combobox, 75x23px Buttons at 96 DPI), high-DPI
DLU scaling, and native modal parent behavior.
"""

from __future__ import annotations

import ctypes
from ctypes import wintypes
import struct
import sys

# Win32 constants
_IDOK = 1
_IDCANCEL = 2
_IDC_PROMPT = 100
_IDC_INPUT = 101
_IDC_EDIT = _IDC_INPUT
_IDC_COMBO = _IDC_INPUT

_WS_CHILD = 0x40000000
_WS_VISIBLE = 0x10000000
_WS_VSCROLL = 0x00200000
_WS_TABSTOP = 0x00010000
_WS_GROUP = 0x00020000
_WS_POPUP = 0x80000000
_WS_CAPTION = 0x00C00000
_WS_SYSMENU = 0x00080000

_WS_EX_CLIENTEDGE = 0x00000200

_DS_SETFONT = 0x0040

_SS_LEFT = 0x0000
_SS_NOPREFIX = 0x0080

_ES_LEFT = 0x0000
_ES_AUTOHSCROLL = 0x0080

_CBS_DROPDOWNLIST = 0x0003
_CBS_HASSTRINGS = 0x0200

_BS_PUSHBUTTON = 0x0000
_BS_AUTOCHECKBOX = 0x0003
_BM_GETCHECK = 0x00F0
_BM_SETCHECK = 0x00F1
_BS_DEFPUSHBUTTON = 0x0001
_BM_SETSTYLE = 0x00F4

_WM_SETFOCUS = 0x0007
_WM_KILLFOCUS = 0x0008
_WM_PAINT = 0x000F
_WM_ERASEBKGND = 0x0014
_WM_GETFONT = 0x0031
_WM_GETICON = 0x007F
_WM_SETICON = 0x0080
_WM_NCDESTROY = 0x0082
_WM_INITDIALOG = 0x0110
_WM_COMMAND = 0x0111
_WM_UPDATEUISTATE = 0x0128
_WM_CTLCOLORSTATIC = 0x0138
_WM_APP_SYNC_FOCUS = 0x8001

_GWLP_WNDPROC = -4
_UIS_SET = 1
_UISF_HIDEFOCUS = 0x1
_COLORREF_FOCUS = 0x00D77800  # Windows 10 accent focus blue (#0078D7 in 0x00BBGGRR)

_EM_SETSEL = 0x00B1
_EM_GETRECT = 0x00B2

_CB_ADDSTRING = 0x0143
_CB_GETCURSEL = 0x0147
_CB_SETCURSEL = 0x014E

_ICON_SMALL = 0
_ICON_BIG = 1
_GCLP_HICON = -14
_GCLP_HICONSM = -34

_GA_ROOT = 2
_MONITOR_DEFAULTTONEAREST = 2
_SWP_NOSIZE = 0x0001
_SWP_NOMOVE = 0x0002
_SWP_NOZORDER = 0x0004
_SWP_NOACTIVATE = 0x0010

_WHITE_BRUSH = 0
_COLOR_WINDOWTEXT = 8
_COLOR_BTNFACE = 15

# Dialog layout in Dialog Template Units (DLUs) — auto-scaled by Windows DPI
_DLG_W = 170  # ~314px window width at 96 DPI (matches native Confirm dialog proportions)
_DLG_H = 72
_FOOTER_Y = 48
_BTN_W = 43  # 75px at 96 DPI (matches native Windows MessageBoxW buttons)
_BTN_H = 12  # 23px at 96 DPI (matches native Windows MessageBoxW buttons)
_BTN_GAP = 4


class _TEXTMETRICW(ctypes.Structure):
    _fields_ = [
        ("tmHeight", wintypes.LONG),
        ("tmAscent", wintypes.LONG),
        ("tmDescent", wintypes.LONG),
        ("tmInternalLeading", wintypes.LONG),
        ("tmExternalLeading", wintypes.LONG),
        ("tmAveCharWidth", wintypes.LONG),
        ("tmMaxCharWidth", wintypes.LONG),
        ("tmWeight", wintypes.LONG),
        ("tmOverhang", wintypes.LONG),
        ("tmDigitizedAspectX", wintypes.LONG),
        ("tmDigitizedAspectY", wintypes.LONG),
        ("tmFirstChar", wintypes.WCHAR),
        ("tmLastChar", wintypes.WCHAR),
        ("tmDefaultChar", wintypes.WCHAR),
        ("tmBreakChar", wintypes.WCHAR),
        ("tmItalic", ctypes.c_byte),
        ("tmUnderlined", ctypes.c_byte),
        ("tmStruckOut", ctypes.c_byte),
        ("tmPitchAndFamily", ctypes.c_byte),
        ("tmCharSet", ctypes.c_byte),
    ]


class _MONITORINFO(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD),
        ("rcMonitor", wintypes.RECT),
        ("rcWork", wintypes.RECT),
        ("dwFlags", wintypes.DWORD),
    ]


class _PAINTSTRUCT(ctypes.Structure):
    _fields_ = [
        ("hdc", wintypes.HDC),
        ("fErase", wintypes.BOOL),
        ("rcPaint", wintypes.RECT),
        ("fRestore", wintypes.BOOL),
        ("fIncUpdate", wintypes.BOOL),
        ("rgbReserved", ctypes.c_byte * 32),
    ]


def _align4(buf: bytearray) -> None:
    rem = len(buf) & 3
    if rem:
        buf.extend(b"\x00" * (4 - rem))


def _pack_utf16z(text: str) -> bytes:
    return text.encode("utf-16-le") + b"\x00\x00"


def _pack_item(
    *,
    ex_style: int,
    style: int,
    x: int,
    y: int,
    cx: int,
    cy: int,
    ctrl_id: int,
    class_atom: int,
    text: str,
) -> bytes:
    out = bytearray()
    out.extend(
        struct.pack(
            "<IIIhhhhIH",
            0,  # helpID
            ex_style,
            style,
            x,
            y,
            cx,
            cy,
            ctrl_id,
            0xFFFF,  # predefined class atom marker
        )
    )
    out.extend(struct.pack("<H", class_atom))
    out.extend(_pack_utf16z(text))
    out.extend(struct.pack("<H", 0))  # extraCount
    return bytes(out)


def _build_dialog_template(
    title: str,
    prompt: str,
    input_item: dict[str, object],
    *,
    ok_text: str = "OK",
) -> bytes:
    """Build a Windows `DLGTEMPLATEEX` binary template for a single-field modal dialog."""
    buf = bytearray()
    dlg_style = _WS_POPUP | _WS_CAPTION | _WS_SYSMENU | _DS_SETFONT
    buf.extend(
        struct.pack(
            "<HHIIIHhhhhHH",
            1,  # dlgVer
            0xFFFF,  # signature
            0,  # helpID
            0,  # exStyle (allow title-bar icon inherited from owner)
            dlg_style,  # style
            4,  # cDlgItems
            0,  # x
            0,  # y
            _DLG_W,  # cx
            _DLG_H,  # cy
            0,  # menu
            0,  # windowClass
        )
    )
    buf.extend(_pack_utf16z(title))
    # Font specification (because DS_SETFONT is set)
    buf.extend(struct.pack("<HHBB", 9, 400, 0, 1))  # 9pt Regular, DEFAULT_CHARSET
    buf.extend(_pack_utf16z("Segoe UI"))

    items = (
        # 1. Prompt label
        dict(
            ex_style=0,
            style=_WS_CHILD | _WS_VISIBLE | _SS_LEFT | _SS_NOPREFIX,
            x=12,
            y=10,
            cx=_DLG_W - 24,
            cy=12,
            ctrl_id=_IDC_PROMPT,
            class_atom=0x0082,  # STATIC
            text=prompt,
        ),
        # 2. Primary input control (EDIT or COMBOBOX)
        input_item,
        # 3. Primary action button (default — 75x23 px at 96 DPI, matching MessageBoxW)
        dict(
            ex_style=0,
            style=_WS_CHILD | _WS_VISIBLE | _WS_TABSTOP | _WS_GROUP | _BS_DEFPUSHBUTTON,
            x=_DLG_W - 12 - _BTN_W - _BTN_GAP - _BTN_W,
            y=_FOOTER_Y + 6,
            cx=_BTN_W,
            cy=_BTN_H,
            ctrl_id=_IDOK,
            class_atom=0x0080,  # BUTTON
            text=ok_text,
        ),
        # 4. Cancel button
        dict(
            ex_style=0,
            style=_WS_CHILD | _WS_VISIBLE | _WS_TABSTOP | _BS_PUSHBUTTON,
            x=_DLG_W - 12 - _BTN_W,
            y=_FOOTER_Y + 6,
            cx=_BTN_W,
            cy=_BTN_H,
            ctrl_id=_IDCANCEL,
            class_atom=0x0080,  # BUTTON
            text="Cancel",
        ),
    )

    for item in items:
        _align4(buf)
        buf.extend(_pack_item(**item))

    return bytes(buf)


def _setup_win32_apis():
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    gdi32 = ctypes.WinDLL("gdi32", use_last_error=True)

    int_ptr = ctypes.c_ssize_t
    dlgproc_t = ctypes.WINFUNCTYPE(int_ptr, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)

    user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
    user32.GetAncestor.restype = wintypes.HWND

    user32.IsWindowVisible.argtypes = [wintypes.HWND]
    user32.IsWindowVisible.restype = wintypes.BOOL

    user32.DialogBoxIndirectParamW.argtypes = [
        wintypes.HINSTANCE,
        ctypes.c_void_p,
        wintypes.HWND,
        dlgproc_t,
        wintypes.LPARAM,
    ]
    user32.DialogBoxIndirectParamW.restype = int_ptr

    user32.EndDialog.argtypes = [wintypes.HWND, int_ptr]
    user32.EndDialog.restype = wintypes.BOOL

    user32.GetDlgItem.argtypes = [wintypes.HWND, ctypes.c_int]
    user32.GetDlgItem.restype = wintypes.HWND

    user32.SetDlgItemTextW.argtypes = [wintypes.HWND, ctypes.c_int, wintypes.LPCWSTR]
    user32.SetDlgItemTextW.restype = wintypes.BOOL

    user32.GetWindowTextLengthW.argtypes = [wintypes.HWND]
    user32.GetWindowTextLengthW.restype = ctypes.c_int

    user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    user32.GetWindowTextW.restype = ctypes.c_int

    user32.SetFocus.argtypes = [wintypes.HWND]
    user32.SetFocus.restype = wintypes.HWND

    user32.GetFocus.argtypes = []
    user32.GetFocus.restype = wintypes.HWND

    user32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    user32.SendMessageW.restype = int_ptr

    user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    user32.PostMessageW.restype = wintypes.BOOL

    user32.CallWindowProcW.argtypes = [ctypes.c_void_p, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    user32.CallWindowProcW.restype = int_ptr

    user32.InvalidateRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT), wintypes.BOOL]
    user32.InvalidateRect.restype = wintypes.BOOL

    user32.FrameRect.argtypes = [wintypes.HDC, ctypes.POINTER(wintypes.RECT), wintypes.HBRUSH]
    user32.FrameRect.restype = ctypes.c_int

    set_window_long_ptr = getattr(user32, "SetWindowLongPtrW", user32.SetWindowLongW)
    set_window_long_ptr.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
    set_window_long_ptr.restype = ctypes.c_void_p

    user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
    user32.GetWindowRect.restype = wintypes.BOOL

    user32.GetClientRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
    user32.GetClientRect.restype = wintypes.BOOL

    user32.SetWindowPos.argtypes = [
        wintypes.HWND,
        wintypes.HWND,
        ctypes.c_int,
        ctypes.c_int,
        ctypes.c_int,
        ctypes.c_int,
        wintypes.UINT,
    ]
    user32.SetWindowPos.restype = wintypes.BOOL

    user32.MapDialogRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
    user32.MapDialogRect.restype = wintypes.BOOL

    user32.MonitorFromWindow.argtypes = [wintypes.HWND, wintypes.DWORD]
    user32.MonitorFromWindow.restype = wintypes.HANDLE

    user32.GetMonitorInfoW.argtypes = [wintypes.HANDLE, ctypes.POINTER(_MONITORINFO)]
    user32.GetMonitorInfoW.restype = wintypes.BOOL

    user32.BeginPaint.argtypes = [wintypes.HWND, ctypes.POINTER(_PAINTSTRUCT)]
    user32.BeginPaint.restype = wintypes.HDC

    user32.EndPaint.argtypes = [wintypes.HWND, ctypes.POINTER(_PAINTSTRUCT)]
    user32.EndPaint.restype = wintypes.BOOL

    user32.FillRect.argtypes = [wintypes.HDC, ctypes.POINTER(wintypes.RECT), wintypes.HBRUSH]
    user32.FillRect.restype = ctypes.c_int

    user32.GetSysColor.argtypes = [ctypes.c_int]
    user32.GetSysColor.restype = wintypes.DWORD

    user32.GetSysColorBrush.argtypes = [ctypes.c_int]
    user32.GetSysColorBrush.restype = wintypes.HBRUSH

    user32.GetDC.argtypes = [wintypes.HWND]
    user32.GetDC.restype = wintypes.HDC

    user32.ReleaseDC.argtypes = [wintypes.HWND, wintypes.HDC]
    user32.ReleaseDC.restype = ctypes.c_int

    get_class_long = getattr(user32, "GetClassLongPtrW", user32.GetClassLongW)
    get_class_long.argtypes = [wintypes.HWND, ctypes.c_int]
    get_class_long.restype = ctypes.c_size_t

    gdi32.GetStockObject.argtypes = [ctypes.c_int]
    gdi32.GetStockObject.restype = wintypes.HGDIOBJ

    gdi32.SelectObject.argtypes = [wintypes.HDC, wintypes.HGDIOBJ]
    gdi32.SelectObject.restype = wintypes.HGDIOBJ

    gdi32.GetTextMetricsW.argtypes = [wintypes.HDC, ctypes.POINTER(_TEXTMETRICW)]
    gdi32.GetTextMetricsW.restype = wintypes.BOOL

    gdi32.CreateSolidBrush.argtypes = [wintypes.COLORREF]
    gdi32.CreateSolidBrush.restype = wintypes.HBRUSH

    gdi32.DeleteObject.argtypes = [wintypes.HGDIOBJ]
    gdi32.DeleteObject.restype = wintypes.BOOL

    gdi32.SetBkColor.argtypes = [wintypes.HDC, wintypes.COLORREF]
    gdi32.SetBkColor.restype = wintypes.COLORREF

    gdi32.SetTextColor.argtypes = [wintypes.HDC, wintypes.COLORREF]
    gdi32.SetTextColor.restype = wintypes.COLORREF

    return user32, gdi32, dlgproc_t, get_class_long, set_window_long_ptr


_WIN32_APIS = None


def _get_win32_apis():
    global _WIN32_APIS
    if _WIN32_APIS is None:
        _WIN32_APIS = _setup_win32_apis()
    return _WIN32_APIS


def _center_over_owner(user32, hwnd: int, owner_hwnd: int) -> None:
    dlg_rc = wintypes.RECT()
    if not user32.GetWindowRect(hwnd, ctypes.byref(dlg_rc)):
        return
    w = dlg_rc.right - dlg_rc.left
    h = dlg_rc.bottom - dlg_rc.top

    ref_hwnd = owner_hwnd if (owner_hwnd and user32.IsWindowVisible(owner_hwnd)) else hwnd
    mon = user32.MonitorFromWindow(ref_hwnd, _MONITOR_DEFAULTTONEAREST)
    mi = _MONITORINFO(cbSize=ctypes.sizeof(_MONITORINFO))
    has_mon = bool(mon and user32.GetMonitorInfoW(mon, ctypes.byref(mi)))

    owner_rc = wintypes.RECT()
    if owner_hwnd and user32.IsWindowVisible(owner_hwnd) and user32.GetWindowRect(owner_hwnd, ctypes.byref(owner_rc)):
        x = owner_rc.left + ((owner_rc.right - owner_rc.left) - w) // 2
        y = owner_rc.top + ((owner_rc.bottom - owner_rc.top) - h) // 2
    elif has_mon:
        work = mi.rcWork
        x = work.left + ((work.right - work.left) - w) // 2
        y = work.top + ((work.bottom - work.top) - h) // 2
    else:
        return

    if has_mon:
        work = mi.rcWork
        x = max(work.left, min(x, work.right - w))
        y = max(work.top, min(y, work.bottom - h))

    user32.SetWindowPos(hwnd, 0, x, y, 0, 0, _SWP_NOSIZE | _SWP_NOZORDER | _SWP_NOACTIVATE)


def _run_win32_dialog(
    parent_tk_widget,
    title: str,
    prompt: str,
    input_item: dict[str, object],
    *,
    ok_text: str,
    init_control,
    read_value,
    exclusive_input_focus: bool = False,
    _on_init=None,
):
    """Shared Win32 modal dialog runner (white top, 1px divider, gray button bar, owner icon)."""
    if sys.platform != "win32":
        return False, None

    try:
        user32, gdi32, dlgproc_t, get_class_long, set_window_long_ptr = _get_win32_apis()
    except Exception:
        return False, None

    owner_hwnd = 0
    icon_source_hwnd = 0
    if parent_tk_widget is not None:
        try:
            raw_id = int(parent_tk_widget.winfo_id())
            root_hwnd = int(user32.GetAncestor(raw_id, _GA_ROOT) or raw_id)
            if root_hwnd:
                icon_source_hwnd = root_hwnd
                if user32.IsWindowVisible(root_hwnd):
                    owner_hwnd = root_hwnd
        except Exception:
            owner_hwnd = 0
            icon_source_hwnd = 0

    template_bytes = _build_dialog_template(title, prompt, input_item, ok_text=ok_text)
    template_buf = ctypes.create_string_buffer(template_bytes)

    white_brush = gdi32.GetStockObject(_WHITE_BRUSH)
    divider_brush = gdi32.CreateSolidBrush(0x00DFDFDF)
    footer_brush = user32.GetSysColorBrush(_COLOR_BTNFACE)

    state: dict[str, object] = {"value": None, "footer_y_px": 0}

    def dlg_proc(hwnd: int, msg: int, wparam: int, lparam: int) -> int:
        if msg == _WM_INITDIALOG:
            if icon_source_hwnd:
                h_ico_sm = user32.SendMessageW(icon_source_hwnd, _WM_GETICON, _ICON_SMALL, 0) or get_class_long(
                    icon_source_hwnd, _GCLP_HICONSM
                )
                h_ico_big = user32.SendMessageW(icon_source_hwnd, _WM_GETICON, _ICON_BIG, 0) or get_class_long(
                    icon_source_hwnd, _GCLP_HICON
                )
                if h_ico_sm:
                    user32.SendMessageW(hwnd, _WM_SETICON, _ICON_SMALL, h_ico_sm)
                if h_ico_big:
                    user32.SendMessageW(hwnd, _WM_SETICON, _ICON_BIG, h_ico_big)

            rc_map = wintypes.RECT(0, _FOOTER_Y, 0, _FOOTER_Y)
            user32.MapDialogRect(hwnd, ctypes.byref(rc_map))
            state["footer_y_px"] = rc_map.top

            _center_over_owner(user32, hwnd, owner_hwnd)
            h_ctrl = user32.GetDlgItem(hwnd, _IDC_INPUT)
            if h_ctrl:
                init_control(user32, gdi32, dlgproc_t, set_window_long_ptr, hwnd, h_ctrl)
                user32.SetFocus(h_ctrl)
                if exclusive_input_focus:
                    h_ok = user32.GetDlgItem(hwnd, _IDOK)
                    if h_ok:
                        user32.SendMessageW(h_ok, _BM_SETSTYLE, _BS_PUSHBUTTON, 1)
                    user32.PostMessageW(hwnd, _WM_APP_SYNC_FOCUS, 0, 0)
            if _on_init is not None:
                _on_init(hwnd, h_ctrl)
            return 0  # Keep explicit focus on the primary input control

        if msg == _WM_APP_SYNC_FOCUS and exclusive_input_focus:
            h_ctrl = user32.GetDlgItem(hwnd, _IDC_INPUT)
            if h_ctrl and user32.GetFocus() == h_ctrl:
                h_ok = user32.GetDlgItem(hwnd, _IDOK)
                if h_ok:
                    user32.SendMessageW(h_ok, _BM_SETSTYLE, _BS_PUSHBUTTON, 1)
            return 1

        if msg == _WM_ERASEBKGND:
            return 1

        if msg == _WM_PAINT:
            ps = _PAINTSTRUCT()
            hdc = user32.BeginPaint(hwnd, ctypes.byref(ps))
            if hdc:
                client = wintypes.RECT()
                user32.GetClientRect(hwnd, ctypes.byref(client))
                fy = int(state["footer_y_px"]) or (client.bottom * 2 // 3)
                top_rc = wintypes.RECT(0, 0, client.right, fy)
                div_rc = wintypes.RECT(0, fy, client.right, fy + 1)
                bot_rc = wintypes.RECT(0, fy + 1, client.right, client.bottom)
                user32.FillRect(hdc, ctypes.byref(top_rc), white_brush)
                user32.FillRect(hdc, ctypes.byref(div_rc), divider_brush)
                user32.FillRect(hdc, ctypes.byref(bot_rc), footer_brush)
                user32.EndPaint(hwnd, ctypes.byref(ps))
            return 1

        if msg == _WM_CTLCOLORSTATIC:
            hdc = wparam
            gdi32.SetBkColor(hdc, 0x00FFFFFF)
            gdi32.SetTextColor(hdc, user32.GetSysColor(_COLOR_WINDOWTEXT))
            return int(white_brush)

        if msg == _WM_COMMAND:
            cmd_id = wparam & 0xFFFF
            notify = (wparam >> 16) & 0xFFFF
            if notify in (0, 1) and cmd_id == _IDOK:
                h_ctrl = user32.GetDlgItem(hwnd, _IDC_INPUT)
                state["value"] = read_value(user32, hwnd, h_ctrl)
                user32.EndDialog(hwnd, _IDOK)
                return 1
            if notify in (0, 1) and cmd_id == _IDCANCEL:
                state["value"] = None
                user32.EndDialog(hwnd, _IDCANCEL)
                return 1

        return 0

    proc = dlgproc_t(dlg_proc)
    try:
        rc = user32.DialogBoxIndirectParamW(
            0,
            ctypes.addressof(template_buf),
            owner_hwnd,
            proc,
            0,
        )
    finally:
        if divider_brush:
            gdi32.DeleteObject(divider_brush)

    if rc == -1:
        return False, None
    return True, state["value"] if rc == _IDOK else None


def ask_text_win32(
    parent_tk_widget,
    title: str,
    prompt: str,
    *,
    initialvalue: str = "",
    ok_text: str = "OK",
    _on_init=None,
) -> tuple[bool, str | None]:
    """Display a real Win32 modal single-line text input dialog."""
    init_text = initialvalue or ""
    input_item = dict(
        ex_style=_WS_EX_CLIENTEDGE,
        style=_WS_CHILD | _WS_VISIBLE | _WS_TABSTOP | _WS_GROUP | _ES_LEFT | _ES_AUTOHSCROLL,
        x=12,
        y=24,
        cx=_DLG_W - 24,
        cy=12,
        ctrl_id=_IDC_EDIT,
        class_atom=0x0081,  # EDIT
        text="",
    )

    def init_edit(user32, gdi32, _dlgproc_t, _set_wlp, hwnd: int, h_edit: int) -> None:
        # Size single-line EDIT height to font metrics so text sits vertically centered
        wrc = wintypes.RECT()
        crc = wintypes.RECT()
        erc = wintypes.RECT()
        if user32.GetWindowRect(h_edit, ctypes.byref(wrc)) and user32.GetClientRect(h_edit, ctypes.byref(crc)):
            user32.SendMessageW(h_edit, _EM_GETRECT, 0, ctypes.addressof(erc))
            hfont = user32.SendMessageW(h_edit, _WM_GETFONT, 0, 0)
            hdc = user32.GetDC(h_edit)
            if hdc:
                old_font = gdi32.SelectObject(hdc, hfont) if hfont else 0
                tm = _TEXTMETRICW()
                got_tm = bool(gdi32.GetTextMetricsW(hdc, ctypes.byref(tm)))
                if old_font:
                    gdi32.SelectObject(hdc, old_font)
                user32.ReleaseDC(h_edit, hdc)
                if got_tm and tm.tmHeight > 0:
                    nc_h = (wrc.bottom - wrc.top) - (crc.bottom - crc.top)
                    top_pad = max(1, erc.top)
                    target_h = nc_h + tm.tmHeight + (2 * top_pad)
                    user32.SetWindowPos(
                        h_edit,
                        0,
                        0,
                        0,
                        wrc.right - wrc.left,
                        target_h,
                        _SWP_NOMOVE | _SWP_NOZORDER | _SWP_NOACTIVATE,
                    )
        if init_text:
            user32.SetDlgItemTextW(hwnd, _IDC_EDIT, init_text)
        user32.SendMessageW(h_edit, _EM_SETSEL, 0, -1)

    def read_edit(user32, _hwnd: int, h_edit: int) -> str:
        if not h_edit:
            return ""
        length = user32.GetWindowTextLengthW(h_edit)
        buf = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(h_edit, buf, length + 1)
        return buf.value

    return _run_win32_dialog(
        parent_tk_widget,
        title,
        prompt,
        input_item,
        ok_text=ok_text,
        init_control=init_edit,
        read_value=read_edit,
        _on_init=_on_init,
    )


def ask_checkbox_win32(parent_tk_widget, title: str, prompt: str, label: str, *,
                       checked: bool, _on_init=None) -> tuple[bool, bool | None]:
    """Return the checkbox value on OK, or None when dismissed."""
    item = dict(
        ex_style=0,
        style=_WS_CHILD | _WS_VISIBLE | _WS_TABSTOP | _WS_GROUP | _BS_AUTOCHECKBOX,
        x=12, y=24, cx=_DLG_W - 24, cy=14,
        ctrl_id=_IDC_INPUT, class_atom=0x0080, text=label,
    )

    def init_checkbox(user32, _gdi, _proc, _set_proc, _dialog, control):
        user32.SendMessageW(control, _BM_SETCHECK, int(checked), 0)

    def read_checkbox(user32, _dialog, control):
        return user32.SendMessageW(control, _BM_GETCHECK, 0, 0) == 1

    return _run_win32_dialog(
        parent_tk_widget, title, prompt, item, ok_text="OK",
        init_control=init_checkbox, read_value=read_checkbox, _on_init=_on_init,
    )


def ask_choice_win32(
    parent_tk_widget,
    title: str,
    prompt: str,
    choices: list[str] | tuple[str, ...],
    *,
    initial_index: int = 0,
    ok_text: str = "OK",
    _on_init=None,
) -> tuple[bool, int | None]:
    """Display a real Win32 modal readonly ComboBox selection dialog."""
    if not choices:
        return True, None
    safe_idx = initial_index if 0 <= initial_index < len(choices) else 0
    input_item = dict(
        ex_style=0,
        style=_WS_CHILD | _WS_VISIBLE | _WS_TABSTOP | _WS_GROUP | _WS_VSCROLL | _CBS_DROPDOWNLIST | _CBS_HASSTRINGS,
        x=12,
        y=24,
        cx=_DLG_W - 24,
        cy=120,  # includes dropdown list height; collapsed box auto-sizes to native height
        ctrl_id=_IDC_COMBO,
        class_atom=0x0085,  # COMBOBOX
        text="",
    )

    combo_refs: list[object] = []
    focus_brush_holder: list[int] = []

    def init_combo(user32, gdi32, dlgproc_t, set_window_long_ptr, dlg_hwnd: int, h_combo: int) -> None:
        for text in choices:
            buf = ctypes.create_unicode_buffer(text)
            user32.SendMessageW(h_combo, _CB_ADDSTRING, 0, ctypes.addressof(buf))
        user32.SendMessageW(h_combo, _CB_SETCURSEL, safe_idx, 0)

        # Suppress Win95 dotted focus rect inside CBS_DROPDOWNLIST and draw crisp 1px #0078D7 focus border
        user32.SendMessageW(h_combo, _WM_UPDATEUISTATE, _UIS_SET | (_UISF_HIDEFOCUS << 16), 0)
        focus_brush = gdi32.CreateSolidBrush(_COLORREF_FOCUS)
        if focus_brush:
            focus_brush_holder.append(focus_brush)
            old_proc_holder: list[int] = [0]

            def combo_wndproc(h: int, msg: int, wp: int, lp: int) -> int:
                if not old_proc_holder[0]:
                    return 0
                if msg == _WM_UPDATEUISTATE:
                    wp = _UIS_SET | (_UISF_HIDEFOCUS << 16)
                res = user32.CallWindowProcW(old_proc_holder[0], h, msg, wp, lp)
                if msg == _WM_PAINT and user32.GetFocus() == h:
                    hdc = user32.GetDC(h)
                    if hdc:
                        rc = wintypes.RECT()
                        user32.GetClientRect(h, ctypes.byref(rc))
                        user32.FrameRect(hdc, ctypes.byref(rc), focus_brush)
                        user32.ReleaseDC(h, hdc)
                elif msg == _WM_SETFOCUS:
                    user32.InvalidateRect(h, None, True)
                    # Clear default-button border on Add while dropdown itself has focus (no double-focus)
                    user32.PostMessageW(dlg_hwnd, _WM_APP_SYNC_FOCUS, 0, 0)
                elif msg == _WM_KILLFOCUS:
                    user32.InvalidateRect(h, None, True)
                elif msg == _WM_NCDESTROY and old_proc_holder[0]:
                    set_window_long_ptr(h, _GWLP_WNDPROC, old_proc_holder[0])
                return res

            cb_proc = dlgproc_t(combo_wndproc)
            combo_refs.append(cb_proc)
            old_proc = set_window_long_ptr(h_combo, _GWLP_WNDPROC, ctypes.cast(cb_proc, ctypes.c_void_p).value)
            if old_proc:
                old_proc_holder[0] = old_proc

    def read_combo(user32, _hwnd: int, h_combo: int) -> int | None:
        if not h_combo:
            return None
        idx = int(user32.SendMessageW(h_combo, _CB_GETCURSEL, 0, 0))
        return idx if 0 <= idx < len(choices) else None

    try:
        return _run_win32_dialog(
            parent_tk_widget,
            title,
            prompt,
            input_item,
            ok_text=ok_text,
            init_control=init_combo,
            read_value=read_combo,
            exclusive_input_focus=True,
            _on_init=_on_init,
        )
    finally:
        if focus_brush_holder:
            try:
                _user32, gdi32, *_ = _get_win32_apis()
                for br in focus_brush_holder:
                    gdi32.DeleteObject(br)
            except Exception:
                pass
