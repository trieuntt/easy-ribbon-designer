"""
make_icon.py
────────────
Thiết kế icon chuyên nghiệp cho Office Ribbon Studio v5.0 bằng PyQt5.
Tạo icon đa kích thước [256, 128, 64, 48, 32, 24, 16] chuẩn Windows ICO (32-bit BGRA DIB + PNG 256)
đảm bảo hiển thị sắc nét từng pixel trên Windows 10/11 taskbar, titlebar, Alt+Tab và Explorer.

Chạy: python make_icon.py
"""

import os
import struct
import sys
from pathlib import Path

from project_dependencies import ensure_packages

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

if __name__ == "__main__" and not ensure_packages({"PyQt5": "PyQt5"}):
    raise SystemExit(1)

try:
    from PyQt5.QtCore import QBuffer, QByteArray, QIODevice, QPointF, QRectF, Qt
    from PyQt5.QtGui import (
        QColor,
        QImage,
        QLinearGradient,
        QPainter,
        QPainterPath,
        QPen,
    )
    from PyQt5.QtWidgets import QApplication

    HAS_QT = True
except ImportError:
    HAS_QT = False

SIZES = [256, 128, 64, 48, 32, 24, 16]
OUT_DIR = Path(__file__).resolve().parent / "assets"
OUT_DIR.mkdir(parents=True, exist_ok=True)
ICO_PATH = OUT_DIR / "app.ico"


def draw_icon(size: int) -> "QImage":
    """
    Vẽ icon ở kích thước size x size theo phong cách Modern Fluent 3D Monogram (Office 365 Standard):
    - Đơn giản, mang tính biểu tượng cao (Iconic Origami Ribbon 'R'): kết hợp giữa chữ "R" (Ribbon) và dải lụa gấp 3D.
    - Nền: Windows 11 Squircle với gradient Executive Office Blue (#0284c7 -> #0369a1 -> #09101d).
    - Họa tiết chìm (Watermark): Khung tab ribbon Office bán trong suốt tạo chiều sâu.
    - Tiền cảnh: Chữ 'R' từ 3 lớp dải ruy-băng lụa xếp tầng: Thân thẳng trắng sáng, Vòng cung Sky Blue, Đuôi dải lụa vát góc Amber Gold.
    - Sắc nét tuyệt đối, không bị rối nét ở mọi kích thước từ 16px đến 256px.
    """
    img = QImage(size, size, QImage.Format_ARGB32)
    img.fill(Qt.transparent)

    p = QPainter(img)
    p.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)
    s = float(size)

    # 1. Base Squircle (Windows 11 Fluent App Tile)
    m = s * 0.05
    bg_r = s * 0.22
    bg_rect = QRectF(m, m, s - 2 * m, s - 2 * m)
    bg_path = QPainterPath()
    bg_path.addRoundedRect(bg_rect, bg_r, bg_r)

    bg_grad = QLinearGradient(0, m, 0, s - m)
    bg_grad.setColorAt(0.0, QColor("#0284c7"))   # Sky 600
    bg_grad.setColorAt(0.42, QColor("#0369a1"))  # Sky 700
    bg_grad.setColorAt(1.0, QColor("#09101d"))   # Midnight Slate Navy
    p.fillPath(bg_path, bg_grad)

    # Viền kính acrylic nhẹ tinh tế (Frosted glass rim)
    rim_pen = QPen(QColor(255, 255, 255, 55), max(1.0, s * 0.015))
    p.setPen(rim_pen)
    p.setBrush(Qt.NoBrush)
    p.drawPath(bg_path)

    # 2. Họa tiết Office Ribbon chìm (Watermark - hiển thị khi size >= 48)
    if size >= 48:
        p.save()
        p.setClipPath(bg_path)
        tab_ghost = QPainterPath()
        tab_ghost.addRoundedRect(QRectF(s * 0.45, s * 0.12, s * 0.38, s * 0.14), s * 0.04, s * 0.04)
        p.fillPath(tab_ghost, QColor(255, 255, 255, 16))

        strip_ghost = QPainterPath()
        strip_ghost.addRoundedRect(QRectF(s * 0.20, s * 0.23, s * 0.68, s * 0.54), s * 0.06, s * 0.06)
        p.fillPath(strip_ghost, QColor(255, 255, 255, 12))

        p.setPen(QPen(QColor(255, 255, 255, 18), max(1.0, s * 0.012)))
        p.drawLine(QPointF(s * 0.48, s * 0.27), QPointF(s * 0.48, s * 0.73))
        p.restore()

    # 3. Bóng đổ mềm mại dưới chữ 'R' (khi size >= 32)
    if size >= 32:
        shadow_path = QPainterPath()
        sh_m = s * 0.025
        shadow_path.addRoundedRect(QRectF(s * 0.23 + sh_m, s * 0.21 + sh_m, s * 0.56, s * 0.59), s * 0.08, s * 0.08)
        p.fillPath(shadow_path, QColor(0, 0, 0, 45))

    # 4. Biểu tượng Origami Ribbon 'R':
    stem_x = s * 0.24
    stem_w = s * 0.18
    stem_top = s * 0.20
    stem_bot = s * 0.80
    stem_r = s * 0.04

    # 4a. Đuôi dải lụa vát góc (Layer 1: Back)
    leg = QPainterPath()
    leg_x1 = stem_x + stem_w * 0.65
    leg_y1 = stem_top + (stem_bot - stem_top) * 0.40
    leg_x2 = s * 0.77
    leg_y2 = stem_bot
    leg_w = stem_w * 0.96

    leg.moveTo(leg_x1, leg_y1)
    leg.lineTo(leg_x1 + leg_w, leg_y1)
    leg.lineTo(leg_x2, leg_y2)
    leg.lineTo(leg_x2 - leg_w * 0.5, leg_y2 - s * 0.045)
    leg.lineTo(leg_x2 - leg_w, leg_y2)
    leg.closeSubpath()

    leg_grad = QLinearGradient(leg_x1, leg_y1, leg_x2, leg_y2)
    leg_grad.setColorAt(0.0, QColor("#38bdf8"))   # Sky 400
    leg_grad.setColorAt(0.60, QColor("#0ea5e9"))  # Sky 500
    leg_grad.setColorAt(1.0, QColor("#f59e0b"))   # Amber 500 accent
    p.fillPath(leg, leg_grad)

    # 4b. Vòng cung lụa Ribbon uốn cong (Layer 2: Middle)
    loop = QPainterPath()
    loop_cx = stem_x + stem_w * 0.5
    loop_top = stem_top
    loop_w = s * 0.39
    loop_h = (stem_bot - stem_top) * 0.57

    loop.moveTo(loop_cx, loop_top)
    loop.cubicTo(loop_cx + loop_w * 1.08, loop_top, loop_cx + loop_w * 1.08, loop_top + loop_h, loop_cx, loop_top + loop_h)
    loop.closeSubpath()

    loop_grad = QLinearGradient(loop_cx, loop_top, loop_cx + loop_w, loop_top + loop_h)
    loop_grad.setColorAt(0.0, QColor("#bae6fd"))  # Sky 200
    loop_grad.setColorAt(0.45, QColor("#38bdf8")) # Sky 400
    loop_grad.setColorAt(1.0, QColor("#0284c7"))  # Sky 600
    p.fillPath(loop, loop_grad)

    hole = QPainterPath()
    hole_top = loop_top + s * 0.105
    hole_h = loop_h - s * 0.21
    hole_w = loop_w * 0.52
    hole.moveTo(loop_cx, hole_top)
    hole.cubicTo(loop_cx + hole_w * 1.15, hole_top, loop_cx + hole_w * 1.15, hole_top + hole_h, loop_cx, hole_top + hole_h)
    hole.closeSubpath()
    p.fillPath(hole, QColor("#0369a1"))

    # 4c. Thân thẳng đứng Ribbon (Layer 3: Forefront)
    stem = QPainterPath()
    stem.addRoundedRect(QRectF(stem_x, stem_top, stem_w, stem_bot - stem_top), stem_r, stem_r)

    stem_grad = QLinearGradient(stem_x, stem_top, stem_x + stem_w, stem_bot)
    stem_grad.setColorAt(0.0, QColor("#ffffff"))   # Pure white
    stem_grad.setColorAt(0.28, QColor("#f0f9ff"))
    stem_grad.setColorAt(0.80, QColor("#e0f2fe"))
    stem_grad.setColorAt(1.0, QColor("#bae6fd"))
    p.fillPath(stem, stem_grad)

    # Nét bóng ngăn cách các lớp dải lụa
    shadow_w = max(1.0, s * 0.018)
    p.setPen(QPen(QColor(15, 23, 42, 55), shadow_w))
    p.drawLine(QPointF(stem_x + stem_w, stem_top + s * 0.04), QPointF(stem_x + stem_w, stem_bot - s * 0.04))

    # 5. Điểm nhấn Sparkle trên đỉnh thân chữ (Studio Diamond Accent)
    if size >= 48:
        sp_cx = stem_x + stem_w * 0.50
        sp_cy = stem_top + stem_w * 0.60
        sp_r = stem_w * 0.32
        sp = QPainterPath()
        sp.moveTo(sp_cx, sp_cy - sp_r)
        sp.quadTo(sp_cx, sp_cy, sp_cx + sp_r, sp_cy)
        sp.quadTo(sp_cx, sp_cy, sp_cx, sp_cy + sp_r)
        sp.quadTo(sp_cx, sp_cy, sp_cx - sp_r, sp_cy)
        sp.quadTo(sp_cx, sp_cy, sp_cx, sp_cy - sp_r)
        sp.closeSubpath()
        p.fillPath(sp, QColor("#0284c7"))

    p.end()
    return img


def png_bytes(img: "QImage") -> bytes:
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.WriteOnly)
    img.save(buf, "PNG")
    return bytes(ba)


def dib_bytes(img: "QImage") -> bytes:
    """Chuyển QImage sang cấu trúc 32-bit BGRA DIB chuẩn của file .ico (BITMAPINFOHEADER + XOR + AND mask)."""
    img = img.convertToFormat(QImage.Format_ARGB32)
    w, h = img.width(), img.height()
    bih = struct.pack("<IIIHHIIIIII", 40, w, h * 2, 1, 32, 0, 0, 0, 0, 0, 0)
    ptr = img.bits()
    ptr.setsize(h * w * 4)
    raw = bytes(ptr)
    stride = w * 4
    xor_rows = b"".join(raw[(h - 1 - y) * stride : (h - y) * stride] for y in range(h))
    and_stride = ((w + 31) // 32) * 4
    and_rows = bytearray(and_stride * h)
    for y in range(h):
        src_y = h - 1 - y
        for x in range(w):
            if raw[(src_y * w + x) * 4 + 3] == 0:
                and_rows[y * and_stride + (x // 8)] |= 1 << (7 - (x % 8))
    return bih + xor_rows + bytes(and_rows)


def build_ico(out_path: Path):
    if not HAS_QT:
        print("[!] PyQt5 chua duoc cai dat. Vui long cai dat: pip install PyQt5")
        sys.exit(1)

    app = QApplication.instance() or QApplication(sys.argv)

    frames = []
    print("[*] Dang ve icon Office Ribbon Studio theo phong cach hien dai...")
    for sz in SIZES:
        img = draw_icon(sz)
        # 256x256 lưu dạng nén PNG chuẩn Windows Vista/10/11
        # Các size < 256 lưu dạng DIB 32-bit BGRA chuẩn Win32 API / Tkinter
        data = png_bytes(img) if sz == 256 else dib_bytes(img)
        frames.append((sz, data))
        print(f"    [+] Tao frame {sz}x{sz} ({len(data)} bytes)")

    # Ghi file ICO theo chuẩn Microsoft ICO format
    header = struct.pack("<HHH", 0, 1, len(frames))
    entries = []
    offset = 6 + 16 * len(frames)

    for sz, data in frames:
        b_w = 0 if sz == 256 else sz
        b_h = 0 if sz == 256 else sz
        entry = struct.pack(
            "<BBBBHHII",
            b_w,
            b_h,
            0,
            0,
            1,
            32,
            len(data),
            offset,
        )
        entries.append(entry)
        offset += len(data)

    with open(out_path, "wb") as f:
        f.write(header)
        for e in entries:
            f.write(e)
        for _, data in frames:
            f.write(data)

    print(f"[OK] Da tao thanh cong file icon da phan giai: {out_path} ({os.path.getsize(out_path):,} bytes)")


if __name__ == "__main__":
    build_ico(ICO_PATH)
