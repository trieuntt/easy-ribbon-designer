"""Attach custom bitmaps to Tk's existing Windows menu bar dropdowns."""

import ctypes
from ctypes import wintypes as w
import sys

from .native_popup import MenuItemInfo, menu_bitmap


class ReturnedMessage(ctypes.Structure):
    # Win32 CWPRETSTRUCT
    _fields_ = [
        ("result", ctypes.c_ssize_t), ("lp", w.LPARAM), ("wp", w.WPARAM),
        ("message", w.UINT), ("hwnd", w.HWND),
    ]


class MenuInfo(ctypes.Structure):
    _fields_ = [
        ("cbSize", w.DWORD), ("fMask", w.DWORD), ("dwStyle", w.DWORD),
        ("cyMax", w.UINT), ("hbrBack", w.HBRUSH), ("dwContextHelpID", w.DWORD),
        ("dwMenuData", ctypes.c_size_t),
    ]


def install_menu_icons(root, bar):
    if sys.platform == "win32":
        return MenuBarIcons(root, bar)


class MenuBarIcons:
    def __init__(self, root, bar):
        self.entries = {}
        self.refresh(bar)
        self.bar = bar
        self.bitmaps = {}
        user = ctypes.WinDLL("user32")
        pointer = ctypes.c_size_t
        result = ctypes.c_ssize_t
        hook_proc = ctypes.WINFUNCTYPE(result, ctypes.c_int, pointer, result)

        def bind(lib, name, restype, *args):
            fn = getattr(lib, name)
            fn.argtypes = args
            fn.restype = restype
            return fn

        self.next_hook = bind(user, "CallNextHookEx", result, w.HHOOK, ctypes.c_int, pointer, result)
        self.unhook = bind(user, "UnhookWindowsHookEx", w.BOOL, w.HHOOK)
        self.get_menu = bind(user, "GetMenu", w.HMENU, w.HWND)
        self.submenu = bind(user, "GetSubMenu", w.HMENU, w.HMENU, w.INT)
        self.count = bind(user, "GetMenuItemCount", w.INT, w.HMENU)
        self.get_info = bind(user, "GetMenuInfo", w.BOOL, w.HMENU, ctypes.POINTER(MenuInfo))
        self.set_info = bind(user, "SetMenuInfo", w.BOOL, w.HMENU, ctypes.POINTER(MenuInfo))
        self.set_item = bind(user, "SetMenuItemInfoW", w.BOOL, w.HMENU, w.UINT,
                             w.BOOL, ctypes.POINTER(MenuItemInfo))
        self.delete = bind(ctypes.WinDLL("gdi32"), "DeleteObject", w.BOOL, w.HBITMAP)
        ancestor = bind(user, "GetAncestor", w.HWND, w.HWND, w.UINT)
        owner = ancestor(root.winfo_id(), 2)  # GA_ROOT
        self.dpi = None
        if hasattr(user, "GetDpiForWindow"):
            self.dpi = bind(user, "GetDpiForWindow", w.UINT, w.HWND)
        # Observe messages after Tk returns. Wrapping Tk's window procedure in
        # a ctypes callback can restore the Python thread state twice on reentry.
        self.owner = owner
        self.callback = hook_proc(self._message)
        install = bind(user, "SetWindowsHookExW", w.HHOOK, ctypes.c_int, hook_proc, w.HINSTANCE, w.DWORD)
        thread_id = bind(user, "GetWindowThreadProcessId", w.DWORD, w.HWND, ctypes.POINTER(w.DWORD))
        self.hook = install(12, self.callback, None, thread_id(owner, None))  # WH_CALLWNDPROCRET
        if not self.hook:
            raise OSError("Cannot attach the Windows menu icon handler")

    def _message(self, code, wp, lp):
        if code >= 0 and lp:
            msg = ReturnedMessage.from_address(lp)
            if msg.hwnd == self.owner:
                try:
                    self._after_message(msg)
                except Exception:
                    sys.excepthook(*sys.exc_info())
        return self.next_hook(None, code, wp, lp)

    def _after_message(self, msg):
        if msg.message == 0x117 and not (msg.lp >> 16):  # WM_INITMENUPOPUP
            menu = self._find(self.get_menu(msg.hwnd), self.entries[self.bar], msg.wp)
            if menu is not None:
                dpi = self.dpi(msg.hwnd) if self.dpi else 96
                self._decorate(msg.wp, menu, round(16 * (dpi or 96) / 96))
        elif msg.message == 0x82:  # WM_NCDESTROY
            self.unhook(self.hook)
            for bitmap in self.bitmaps.values():
                self.delete(bitmap)
            self.bitmaps.clear()

    def refresh(self, menu):
        # Read Tk only during setup or a Tk postcommand. Entering Tcl from
        # a Win32 hook can invalidate _tkinter's saved thread state.
        last = menu.index("end")
        entries = self.entries.setdefault(menu, [])
        entries.clear()
        for index in range(0 if last is None else last + 1):
            kind = menu.type(index)
            child = None
            if kind == "cascade":
                child = menu.nametowidget(menu.entrycget(index, "menu"))
                self.refresh(child)
            icon = getattr(menu, "icons", {}).get(index)
            label = ""
            if icon:
                label = menu.entrycget(index, "label").replace("&", "&&")
                shortcut = menu.entrycget(index, "accelerator")
                if shortcut:
                    label += "\t" + shortcut
            entries.append((kind, child, icon, label))

    def _find(self, handle, entries, target):
        for index, (_, child, _, _) in enumerate(entries):
            if child is None:
                continue
            submenu = self.submenu(handle, index)
            if submenu == target:
                return self.entries[child]
            if submenu:
                found = self._find(submenu, self.entries[child], target)
                if found is not None:
                    return found
        return None

    def _decorate(self, handle, entries, size):
        if self.count(handle) != len(entries):
            return
        # Share the checkmark gutter with bitmaps on command-only menus.
        # Event submenus use the gutter for their assignment checkmarks.
        if not any(icon for _, _, icon, _ in entries):
            return
        style = MenuInfo(cbSize=ctypes.sizeof(MenuInfo), fMask=0x10)  # MIM_STYLE
        if self.get_info(handle, ctypes.byref(style)):
            style.dwStyle |= 0x04000000  # MNS_CHECKORBMP
            self.set_info(handle, ctypes.byref(style))
        for index, (kind, _, icon, label) in enumerate(entries):
            if kind == "separator":
                info = MenuItemInfo(cbSize=ctypes.sizeof(MenuItemInfo),
                                    fMask=0x100, fType=0x800)  # MFT_SEPARATOR
                self.set_item(handle, index, True, ctypes.byref(info))
                continue
            if not icon:
                continue
            key = (icon, size)
            if key not in self.bitmaps:
                self.bitmaps[key] = menu_bitmap(icon, size)
            bitmap = self.bitmaps[key]
            if not bitmap:
                continue
            # Replace only owner-drawing, preserving Tk's IDs, state and submenus.
            info = MenuItemInfo(cbSize=ctypes.sizeof(MenuItemInfo),
                                fMask=0x1C0,  # MIIM_FTYPE | MIIM_STRING | MIIM_BITMAP
                                fType=0, dwTypeData=label, hbmpItem=bitmap)
            self.set_item(handle, index, True, ctypes.byref(info))
