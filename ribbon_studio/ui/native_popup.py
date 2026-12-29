"""Win32 menu artwork and tree popups. Rasterizer adapted from file-finder."""

import ctypes
from ctypes import wintypes as w
from math import cos, pi, sin
import sys
import tkinter as tk


def rect(x, y, width, height):
    return [(x, y), (x + width, y), (x + width, y + height), (x, y + height)]


def rounded(x, y, width, height, radius):
    """Quarter-circle corners on the shared 16-unit icon grid."""
    points = []
    for corner, (cx, cy) in enumerate(rect(x + radius, y + radius,
                                         width - 2 * radius, height - 2 * radius)):
        for step in range(7):
            angle = (corner + 2 + step / 6) * pi / 2
            points.append((cx + radius * cos(angle), cy + radius * sin(angle)))
    return points


def disc(x, y, radius):
    return rounded(x - radius, y - radius, radius * 2, radius * 2, radius)


_BLUE = "#2169B0"
_DARK = "#344D65"
_GREEN = "#10845D"
_GOLD = "#D7850B"
_RED = "#C93E44"
_WHITE = "#FFFFFF"
_LIGHT = "#E5F2FF"
_TAB = [(_BLUE, [(1, 3), (7, 3), (9, 5), (15, 5), (15, 14), (1, 14)]),
        (_LIGHT, rect(3, 7, 10, 5))]
_COPY = [(_BLUE, rounded(2, 1, 9, 11, 1)), (_LIGHT, rect(4, 3, 5, 7)),
         (_BLUE, rounded(5, 4, 9, 11, 1)), (_WHITE, rect(7, 6, 5, 7))]
_UP = [(8, 1), (15, 8), (13.5, 9.5), (9, 5), (9, 15), (7, 15), (7, 5), (2.5, 9.5), (1, 8)]
_UNDO = [(1, 7), (7, 1.5), (7, 5.5), (10, 5.5), (12, 6), (14, 8), (15, 11),
         (15, 14), (13, 14), (12.5, 11), (11, 9), (9, 8), (7, 8), (7, 12.5)]
_SAVE = [(_BLUE, [(1, 1), (12, 1), (15, 4), (15, 14), (14, 15), (2, 15), (1, 14)]),
         (_WHITE, rect(4, 1, 7, 5)), (_DARK, rect(8, 1, 2, 4)),
         (_LIGHT, rect(4, 9, 8, 5)), (_BLUE, rect(5, 11, 6, 1))]
_PENCIL = [(_DARK, [(1, 15), (2, 10), (6, 14)]),
           (_GOLD, [(2, 10), (10, 2), (14, 6), (6, 14)]),
           ("#FFCA58", [(3, 11), (11, 3), (12, 4), (4, 12)]),
           (_DARK, [(11, 2), (12, 1), (15, 4), (14, 5)])]
_FIELD = [(_DARK, rounded(1, 3, 14, 10, 1)), (_WHITE, rect(2, 4, 12, 8))]
_CARET = [(8, 6.5), (13, 6.5), (10.5, 10)]
_LAYERS = {
    "settings": [(_DARK, rect(1, y, 14, 2)) for y in (3, 7, 11)] + [
        (_BLUE, rounded(x, y, 4, 4, 1)) for x, y in ((4, 2), (9, 6), (5, 10))],
    "open": [("#AC6510", [(1, 3), (6, 3), (8, 5), (14, 5), (14, 14), (1, 14)]),
             ("#F4B539", [(3, 7), (15, 7), (13, 14), (1, 14)])],
    "recent": [(_BLUE, disc(8, 8, 7)), (_WHITE, disc(8, 8, 5)),
               (_DARK, [(7, 4), (9, 4), (9, 7.5), (12, 9), (11, 10.5), (7, 8.5)])],
    "save": _SAVE,
    "saveAs": _SAVE + [(_WHITE, [(6, 12), (13, 5), (15, 7), (15, 15), (5, 15)]),
                       (_GOLD, [(7, 12), (11, 8), (14, 11), (10, 15), (6, 15)]),
                       (_DARK, [(11, 8), (12, 7), (15, 10), (14, 11)])],
    "office": [("#D25421", [(1, 4), (10, 1), (14, 3), (14, 13), (10, 15),
                            (1, 12), (10, 13), (10, 4), (4, 6), (4, 11), (1, 12)])],
    "undo": [(_BLUE, _UNDO)],
    "redo": [(_BLUE, [(16 - x, y) for x, y in _UNDO])],
    "exit": [(_DARK, rect(1, 2, 8, 12)), (_WHITE, rect(3, 4, 6, 8)),
             (_RED, [(5, 7), (11, 7), (11, 4), (15, 8), (11, 12), (11, 9), (5, 9)])],
    "xml": [(_BLUE, [(1, 8), (5, 3.5), (6.5, 5), (3.5, 8), (6.5, 11), (5, 12.5)]),
            (_BLUE, [(15, 8), (11, 3.5), (9.5, 5), (12.5, 8), (9.5, 11), (11, 12.5)]),
            (_DARK, [(8.5, 2), (10, 2), (7.5, 14), (6, 14)])],
    "scan": [(_DARK, [(8, 10), (10, 8), (15, 13), (13, 15)]),
             (_BLUE, disc(6.5, 6.5, 5.5)), (_LIGHT, disc(6.5, 6.5, 3.5))],
    "images": [(_DARK, rounded(1, 2, 14, 12, 1)), (_WHITE, rect(2, 3, 12, 10)),
               (_GOLD, disc(5, 6, 1.5)), (_GREEN, [(2, 12), (5, 9), (7, 11),
                                                    (11, 6), (14, 10), (14, 13), (2, 13)])],
    "tab": _TAB,
    "builtin": _TAB + [(_BLUE, rect(4, 8, 3, 3)), (_GREEN, rect(9, 8, 3, 3))],
    "group": [(_BLUE, rounded(x, y, 6, 6, 1)) for x in (1, 9) for y in (1, 9)],
    "button": [(_BLUE, rounded(1, 3, 14, 10, 2)), (_WHITE, rect(5, 7, 6, 2))],
    "toggleButton": [(_GREEN, rounded(1, 4, 14, 8, 4)), (_WHITE, disc(11, 8, 3))],
    "checkBox": [(_GREEN, [(1, 8), (3, 6), (6, 9), (13, 2), (15, 4), (6, 13)])],
    "dropDown": _FIELD + [(_BLUE, _CARET)],
    "comboBox": _FIELD + [(_BLUE, rect(8, 4, 6, 8)), (_WHITE, [(9, 7), (13, 7), (11, 10)]),
                          (_DARK, rect(4, 6, 1, 4))],
    "editBox": _FIELD + [(_BLUE, rect(5, 2, 2, 12)), (_BLUE, rect(4, 1, 4, 1)),
                         (_BLUE, rect(4, 14, 4, 1))],
    "menu": [(_DARK, rounded(1, y, 14, 2, 1)) for y in (3, 7, 11)],
    "splitButton": [(_BLUE, rounded(1, 3, 7, 10, 1)), (_DARK, [(9, 6), (15, 6), (12, 10)])],
    "separator": [(_DARK, rect(7, 1, 2, 14))],
    "item": [(_BLUE, disc(3.5, 8, 2.5)), (_DARK, rect(8, 7, 7, 2))],
    "event": [(_GOLD, [(7, 1), (13, 1), (9, 7), (14, 7), (4, 15), (6, 9), (2, 9)])],
    "rename": _PENCIL,
    "copy": _COPY,
    "duplicate": _COPY + [(_GREEN, disc(11, 11, 4)), (_WHITE, rect(8, 10, 6, 2)),
                          (_WHITE, rect(10, 8, 2, 6))],
    "paste": [(_GOLD, rounded(2, 3, 12, 12, 1)), (_WHITE, rect(4, 5, 8, 8)),
              (_DARK, rounded(5, 1, 6, 5, 1)), (_BLUE, rect(5, 8, 6, 1)), (_BLUE, rect(5, 10, 4, 1))],
    "up": [(_BLUE, _UP)],
    "down": [(_BLUE, [(x, 16 - y) for x, y in _UP])],
    "delete": [(_RED, [(2, 4), (4, 2), (8, 6), (12, 2), (14, 4), (10, 8),
                       (14, 12), (12, 14), (8, 10), (4, 14), (2, 12), (6, 8)])],
}


def menu_pixels(label, size):
    """Rasterize directly at menu DPI with 4x antialiasing and premultiplied BGRA."""
    width = size * 4
    pixels = bytearray(width * width * 4)
    for color, points in _LAYERS[label]:
        ink = bytes.fromhex(color[1:])[::-1] + b'\xff'
        vertices = [(x * width / 16, y * width / 16) for x, y in points]
        edges = list(zip(vertices, vertices[1:] + vertices[:1]))
        for row in range(width):
            y = row + 0.5
            hits = sorted(x1 + (y-y1)*(x2-x1)/(y2-y1)
                          for (x1, y1), (x2, y2) in edges if (y1 > y) != (y2 > y))
            for left, right in zip(hits[::2], hits[1::2]):
                count = round(right) - round(left)
                start = (row * width + round(left)) * 4
                pixels[start:start + count * 4] = ink * count

    result = bytearray()
    for y in range(0, width, 4):
        for x in range(0, width, 4):
            start = (y * width + x) * 4
            block = b''.join(pixels[i:i+16] for i in range(start, start+16*width, 4*width))
            result.extend((sum(block[c::4])+8)//16 for c in range(4))
    return bytes(result)


def menu_bitmap(label, size):
    """Create a top-down 32-bit DIB. The menu owner releases it with DeleteObject."""
    if label not in _LAYERS:
        return None
    pixels = menu_pixels(label, size)
    create = ctypes.WinDLL('gdi32').CreateDIBSection
    create.argtypes = [w.HDC, ctypes.c_void_p, w.UINT, ctypes.POINTER(ctypes.c_void_p),
                       w.HANDLE, w.DWORD]
    create.restype = w.HBITMAP
    # BITMAPINFOHEADER: negative height gives a top-down image, BI_RGB = 0.
    header = (w.DWORD * 10)(40, size, -size, 1 | (32 << 16))
    bits = ctypes.c_void_p()
    bitmap = create(None, header, 0, ctypes.byref(bits), None, 0)
    if bitmap:
        ctypes.memmove(bits, pixels, len(pixels))
    return bitmap


class Popup(tk.Menu):
    """Keep Tk's commands and variables, using Win32 for display on Windows."""

    def __init__(self, master, **options):
        super().__init__(master, tearoff=False, **options)
        self.icons = {}

    def add_command(self, *, icon=None, **options):
        super().add_command(**options)
        self.icons[self.index("end")] = icon

    def add_cascade(self, *, icon=None, **options):
        super().add_cascade(**options)
        self.icons[self.index("end")] = icon

    def show(self, x=None, y=None, *, above=None):
        self.update_idletasks()
        if above is not None:
            x = above.winfo_rootx()
            y = above.winfo_rooty() - 2
        if sys.platform != "win32":
            if above is not None:
                y -= self.winfo_reqheight() + 4
            self.tk_popup(x, y)
            return
        with NativeMenu(self, above) as popup:
            flags = 0x102  # TPM_RETURNCMD | TPM_RIGHTBUTTON
            if above is not None:
                flags |= 0x20  # TPM_BOTTOMALIGN
            choice = popup.track(popup.handle, flags,
                                 x, y, 0, popup.owner, popup.exclude)
        if choice:
            menu, index = popup.commands[choice]
            menu.invoke(index)


class MenuItemInfo(ctypes.Structure):
    _fields_ = [
        ("cbSize", w.UINT), ("fMask", w.UINT), ("fType", w.UINT),
        ("fState", w.UINT), ("wID", w.UINT), ("hSubMenu", w.HMENU),
        ("hbmpChecked", w.HBITMAP), ("hbmpUnchecked", w.HBITMAP),
        ("dwItemData", ctypes.c_size_t), ("dwTypeData", w.LPWSTR),
        ("cch", w.UINT), ("hbmpItem", w.HBITMAP),
    ]


class NativeMenu:
    def __init__(self, menu, above=None):
        user = ctypes.WinDLL("user32", use_last_error=True)

        def bind(name, result, *args):
            fn = getattr(user, name)
            fn.argtypes = args
            fn.restype = result
            return fn

        self.create = bind("CreatePopupMenu", w.HMENU)
        self.append = bind("AppendMenuW", w.BOOL, w.HMENU, w.UINT, ctypes.c_size_t, w.LPCWSTR)
        self.set_item = bind("SetMenuItemInfoW", w.BOOL, w.HMENU, w.UINT, w.BOOL,
                             ctypes.POINTER(MenuItemInfo))
        self.track = bind("TrackPopupMenu", w.UINT, w.HMENU, w.UINT, ctypes.c_int,
                          ctypes.c_int, ctypes.c_int, w.HWND, ctypes.POINTER(w.RECT))
        self.destroy = bind("DestroyMenu", w.BOOL, w.HMENU)
        self.delete = ctypes.WinDLL("gdi32").DeleteObject
        self.delete.argtypes = [w.HBITMAP]
        self.owner = bind("GetAncestor", w.HWND, w.HWND, w.UINT)(menu.winfo_toplevel().winfo_id(), 2)
        try:
            dpi = bind("GetDpiForWindow", w.UINT, w.HWND)(self.owner)
        except AttributeError:
            dpi = 0
        self.size = round(16 * (dpi or menu.winfo_fpixels("1i")) / 96)
        self.menu = menu
        self.commands = {}
        self.bitmaps = {}
        self.exclude = None
        if above is not None:
            x, y = above.winfo_rootx(), above.winfo_rooty()
            self.exclude = ctypes.pointer(w.RECT(x, y, x + above.winfo_width(), y + above.winfo_height()))

    def __enter__(self):
        self.handle = self.create()
        if not self.handle:
            raise ctypes.WinError(ctypes.get_last_error())
        try:
            self._populate(self.handle, self.menu)
        except BaseException:
            self.close()
            raise
        return self

    def __exit__(self, *exc):
        self.close()

    def close(self):
        self.destroy(self.handle)  # Includes attached submenus.
        for bitmap in self.bitmaps.values():
            self.delete(bitmap)

    def _populate(self, handle, menu):
        for index in range(menu.index("end") + 1):
            kind = menu.type(index)
            if kind == "separator":
                if not self.append(handle, 0x800, 0, None):  # MF_SEPARATOR
                    raise ctypes.WinError(ctypes.get_last_error())
                continue
            label = menu.entrycget(index, "label").replace("&", "&&")
            flags = 1 if menu.entrycget(index, "state") == "disabled" else 0  # MF_GRAYED
            if kind == "cascade":
                child = menu.nametowidget(menu.entrycget(index, "menu"))
                submenu = self.create()
                if not submenu:
                    raise ctypes.WinError(ctypes.get_last_error())
                if not self.append(handle, flags | 0x10, submenu, label):  # MF_POPUP
                    error = ctypes.get_last_error()
                    self.destroy(submenu)
                    raise ctypes.WinError(error)
                self._populate(submenu, child)
            else:
                if kind == "checkbutton":
                    value = menu.getvar(menu.entrycget(index, "variable"))
                    if str(value) == str(menu.entrycget(index, "onvalue")):
                        flags |= 8  # MF_CHECKED
                command_id = len(self.commands) + 1
                self.commands[command_id] = (menu, index)
                if not self.append(handle, flags, command_id, label):
                    raise ctypes.WinError(ctypes.get_last_error())

            icon = menu.icons.get(index)
            if icon:
                if icon not in self.bitmaps:
                    self.bitmaps[icon] = menu_bitmap(icon, self.size)
                bitmap = self.bitmaps[icon]
                if bitmap:
                    info = MenuItemInfo(cbSize=ctypes.sizeof(MenuItemInfo),
                                        fMask=0x80, hbmpItem=bitmap)  # MIIM_BITMAP
                    self.set_item(handle, index, True, ctypes.byref(info))
