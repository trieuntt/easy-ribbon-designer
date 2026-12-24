"""Small Windows Shell stock icons for menu actions with an exact visual match."""

from __future__ import annotations

import ctypes
from ctypes import wintypes
import struct
import sys
import tkinter as tk
import zlib


_STOCK_IDS = {"images": 72, "rename": 83, "delete": 84}
_SHGSI_ICON = 0x100
_SHGSI_SMALLICON = 0x1
_DI_NORMAL = 0x3


class _StockIconInfo(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD),
        ("hIcon", wintypes.HICON),
        ("iSysImageIndex", ctypes.c_int),
        ("iIcon", ctypes.c_int),
        ("szPath", wintypes.WCHAR * 260),
    ]


class _BitmapInfoHeader(ctypes.Structure):
    _fields_ = [
        ("biSize", wintypes.DWORD),
        ("biWidth", ctypes.c_long),
        ("biHeight", ctypes.c_long),
        ("biPlanes", wintypes.WORD),
        ("biBitCount", wintypes.WORD),
        ("biCompression", wintypes.DWORD),
        ("biSizeImage", wintypes.DWORD),
        ("biXPelsPerMeter", ctypes.c_long),
        ("biYPelsPerMeter", ctypes.c_long),
        ("biClrUsed", wintypes.DWORD),
        ("biClrImportant", wintypes.DWORD),
    ]


class _BitmapInfo(ctypes.Structure):
    _fields_ = [("bmiHeader", _BitmapInfoHeader), ("bmiColors", wintypes.DWORD)]


def _png_chunk(kind: bytes, data: bytes) -> bytes:
    body = kind + data
    return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body))


def _icon_png(icon_handle: int, width: int, height: int, user32, gdi32) -> bytes | None:
    bitmap_info = _BitmapInfo()
    bitmap_info.bmiHeader.biSize = ctypes.sizeof(_BitmapInfoHeader)
    bitmap_info.bmiHeader.biWidth = width
    bitmap_info.bmiHeader.biHeight = -height  # top-down pixels
    bitmap_info.bmiHeader.biPlanes = 1
    bitmap_info.bmiHeader.biBitCount = 32

    pixels = ctypes.c_void_p()
    bitmap = gdi32.CreateDIBSection(None, ctypes.byref(bitmap_info), 0, ctypes.byref(pixels), None, 0)
    if not bitmap or not pixels.value:
        return None
    dc = gdi32.CreateCompatibleDC(None)
    if not dc:
        gdi32.DeleteObject(bitmap)
        return None
    old_bitmap = gdi32.SelectObject(dc, bitmap)
    try:
        if not user32.DrawIconEx(dc, 0, 0, icon_handle, width, height, 0, None, _DI_NORMAL):
            return None
        bgra = ctypes.string_at(pixels, width * height * 4)
    finally:
        gdi32.SelectObject(dc, old_bitmap)
        gdi32.DeleteDC(dc)
        gdi32.DeleteObject(bitmap)

    if not any(bgra[3::4]):
        return None
    rows = bytearray()
    for y in range(height):
        rows.append(0)  # PNG filter: none
        for x in range(width):
            pos = (y * width + x) * 4
            blue, green, red, alpha = bgra[pos:pos + 4]
            if 0 < alpha < 255:
                # DrawIconEx returns premultiplied color for translucent edges.
                red = min(255, red * 255 // alpha)
                green = min(255, green * 255 // alpha)
                blue = min(255, blue * 255 // alpha)
            rows.extend((red, green, blue, alpha))
    header = struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + _png_chunk(b"IHDR", header)
            + _png_chunk(b"IDAT", zlib.compress(bytes(rows))) + _png_chunk(b"IEND", b""))


def load_native_menu_icons(master: tk.Misc) -> dict[str, tk.PhotoImage]:
    """Use Windows stock icon pixels; leave menus text-only if unavailable."""
    if sys.platform != "win32":
        return {}
    shell32 = ctypes.WinDLL("shell32", use_last_error=True)
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    gdi32 = ctypes.WinDLL("gdi32", use_last_error=True)
    shell32.SHGetStockIconInfo.argtypes = (
        ctypes.c_int, ctypes.c_uint, ctypes.POINTER(_StockIconInfo)
    )
    shell32.SHGetStockIconInfo.restype = ctypes.c_long
    user32.GetSystemMetrics.argtypes = (ctypes.c_int,)
    user32.GetSystemMetrics.restype = ctypes.c_int
    user32.DestroyIcon.argtypes = (wintypes.HICON,)
    user32.DrawIconEx.argtypes = (
        wintypes.HDC, ctypes.c_int, ctypes.c_int, wintypes.HICON,
        ctypes.c_int, ctypes.c_int, ctypes.c_uint, wintypes.HBRUSH, ctypes.c_uint,
    )
    user32.DrawIconEx.restype = wintypes.BOOL
    gdi32.CreateDIBSection.argtypes = (
        wintypes.HDC, ctypes.POINTER(_BitmapInfo), ctypes.c_uint,
        ctypes.POINTER(ctypes.c_void_p), wintypes.HANDLE, ctypes.c_uint,
    )
    gdi32.CreateDIBSection.restype = wintypes.HBITMAP
    gdi32.CreateCompatibleDC.argtypes = (wintypes.HDC,)
    gdi32.CreateCompatibleDC.restype = wintypes.HDC
    gdi32.SelectObject.argtypes = (wintypes.HDC, wintypes.HGDIOBJ)
    gdi32.SelectObject.restype = wintypes.HGDIOBJ
    gdi32.DeleteDC.argtypes = (wintypes.HDC,)
    gdi32.DeleteObject.argtypes = (wintypes.HGDIOBJ,)

    width = max(16, user32.GetSystemMetrics(49))  # SM_CXSMICON
    height = max(16, user32.GetSystemMetrics(50))  # SM_CYSMICON
    images: dict[str, tk.PhotoImage] = {}
    for name, stock_id in _STOCK_IDS.items():
        info = _StockIconInfo()
        info.cbSize = ctypes.sizeof(info)
        try:
            if shell32.SHGetStockIconInfo(stock_id, _SHGSI_ICON | _SHGSI_SMALLICON,
                                           ctypes.byref(info)) != 0 or not info.hIcon:
                continue
            try:
                png = _icon_png(info.hIcon, width, height, user32, gdi32)
            finally:
                user32.DestroyIcon(info.hIcon)
            if png:
                images[name] = tk.PhotoImage(master=master, data=png, format="png")
        except (OSError, tk.TclError):
            continue
    return images
