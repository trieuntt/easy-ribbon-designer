"""Attach custom bitmaps to Tk's existing Windows menu bar dropdowns."""

import ctypes
from ctypes import wintypes as w
import sys

from .native_popup import MenuItemInfo, menu_bitmap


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
        self.bar = bar
        self.bitmaps = {}
        user = ctypes.WinDLL("user32")
        controls = ctypes.WinDLL("comctl32")
        pointer = ctypes.c_size_t
        result = ctypes.c_ssize_t
        message_args = (w.HWND, w.UINT, pointer, result)
        subclass = ctypes.WINFUNCTYPE(result, *message_args, pointer, pointer)

        def bind(lib, name, restype, *args):
            fn = getattr(lib, name)
            fn.argtypes = args
            fn.restype = restype
            return fn

        self.forward = bind(controls, "DefSubclassProc", result, *message_args)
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
        self.callback = subclass(self._message)
        install = bind(controls, "SetWindowSubclass", w.BOOL, w.HWND, subclass, pointer, pointer)
        if not install(owner, self.callback, id(self), 0):
            raise OSError("Cannot attach the Windows menu icon handler")

    def _message(self, hwnd, message, wp, lp, subclass_id, data):
        # Tk runs postcommands and rebuilds its entries before we attach bitmaps.
        result = self.forward(hwnd, message, wp, lp)
        if message == 0x117 and not (lp >> 16):  # WM_INITMENUPOPUP, except system menu
            try:
                menu = self._find(self.get_menu(hwnd), self.bar, wp)
                if menu is not None:
                    dpi = self.dpi(hwnd) if self.dpi else 96
                    self._decorate(wp, menu, round(16 * (dpi or 96) / 96))
            except Exception:
                self.bar._report_exception()
        elif message == 0x82:  # WM_NCDESTROY
            for bitmap in self.bitmaps.values():
                self.delete(bitmap)
            self.bitmaps.clear()
        return result

    def _find(self, handle, menu, target):
        for index in range(self.count(handle)):
            child = self.submenu(handle, index)
            if not child or menu.type(index) != "cascade":
                continue
            model = menu.nametowidget(menu.entrycget(index, "menu"))
            if child == target:
                return model
            found = self._find(child, model, target)
            if found is not None:
                return found
        return None

    def _decorate(self, handle, menu, size):
        last = menu.index("end")
        if last is None or self.count(handle) != last + 1:
            return
        # Share the checkmark gutter with bitmaps on command-only menus.
        # Event submenus use the gutter for their assignment checkmarks.
        if not any(menu.icons.values()):
            return
        style = MenuInfo(cbSize=ctypes.sizeof(MenuInfo), fMask=0x10)  # MIM_STYLE
        if self.get_info(handle, ctypes.byref(style)):
            style.dwStyle |= 0x04000000  # MNS_CHECKORBMP
            self.set_info(handle, ctypes.byref(style))
        for index in range(last + 1):
            if menu.type(index) == "separator":
                info = MenuItemInfo(cbSize=ctypes.sizeof(MenuItemInfo),
                                    fMask=0x100, fType=0x800)  # MFT_SEPARATOR
                self.set_item(handle, index, True, ctypes.byref(info))
                continue
            icon = menu.icons.get(index)
            if not icon:
                continue
            key = (icon, size)
            if key not in self.bitmaps:
                self.bitmaps[key] = menu_bitmap(icon, size)
            bitmap = self.bitmaps[key]
            if not bitmap:
                continue
            label = menu.entrycget(index, "label").replace("&", "&&")
            shortcut = menu.entrycget(index, "accelerator")
            if shortcut:
                label += "\t" + shortcut
            # Replace only owner-drawing, preserving Tk's IDs, state and submenus.
            info = MenuItemInfo(cbSize=ctypes.sizeof(MenuItemInfo),
                                fMask=0x1C0,  # MIIM_FTYPE | MIIM_STRING | MIIM_BITMAP
                                fType=0, dwTypeData=label, hbmpItem=bitmap)
            self.set_item(handle, index, True, ctypes.byref(info))
