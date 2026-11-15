"""
Unified pixel-perfect vector PNG icon vault with full alpha transparency: 16x16 for the
Treeview explorer and context menus; a DPI-scaled set for studio buttons; 16 and 32 px sets
for the Live Preview (normal / large Ribbon controls), all drawn from the same 4x supersampled
shapes.
"""

import math
import tkinter as tk
from PIL import Image, ImageDraw, ImageTk


class UIIconVault:
    """Generates and caches crisp vector PNG icons (16 or 32 px) using Pillow."""

    _images: dict[int, dict] = {}
    _photos: dict[int, dict] = {}
    _photos_root: dict[int, object] = {}

    @classmethod
    def get_images(cls, size: int = 16) -> dict:
        """PIL images of every icon at `size` px (generated once per size)."""
        if size not in cls._images:
            cls._images[size] = cls._generate_images(size)
        return cls._images[size]

    @classmethod
    def get_photos(cls, size: int = 16) -> dict:
        images = cls.get_images(size)
        photos = cls._photos.get(size)
        active_root = getattr(tk, "_default_root", None)
        cache_valid = photos is not None and cls._photos_root.get(size) is active_root
        if cache_valid and photos:
            try:
                next(iter(photos.values())).width()
            except Exception:
                cache_valid = False

        if not cache_valid:
            photos = {k: ImageTk.PhotoImage(img) for k, img in images.items()}
            cls._photos[size] = photos
            cls._photos_root[size] = active_root
        return photos

    @classmethod
    def get(cls, name: str):
        return cls.get_photos().get(name)

    @classmethod
    def _generate_images(cls, size: int = 16) -> dict:
        icons = {}
        S = 4
        CANVAS_SIZE = 16 * S  # Continuous 0..64 space: exact center = 32.0
        C = CANVAS_SIZE / 2.0  # 32.0 -> maps identically to pixel center 7.5

        def new_hi():
            return Image.new("RGBA", (CANVAS_SIZE, CANVAS_SIZE), (0, 0, 0, 0))

        def finish(hi_img: Image.Image) -> Image.Image:
            # BOX averages each 4x4 block without ringing halos on snapped horizontal/vertical strokes.
            # BOX for exact 4x / 2x reductions (16, 32 px); LANCZOS keeps other sizes crisp.
            resample = Image.Resampling.BOX if CANVAS_SIZE % size == 0 else Image.Resampling.LANCZOS
            return hi_img.resize((size, size), resample)

        def box4(x0: int, y0: int, x1: int, y1: int) -> list[int]:
            """Convert inclusive 16x16 pixel bounds to exact 4x subpixel bounds."""
            return [x0 * S, y0 * S, x1 * S + (S - 1), y1 * S + (S - 1)]

        def composite_poly(hi_img: Image.Image, pts: list[tuple[float, float]], fill: tuple[int, int, int, int]):
            """Exact scanline polygon fill at subpixel centers (x+0.5, y+0.5) for zero-skew symmetry."""
            n = len(pts)
            if n < 3:
                return
            ys = [p[1] for p in pts]
            y_min = max(0, int(math.floor(min(ys))))
            y_max = min(CANVAS_SIZE - 1, int(math.ceil(max(ys))))
            layer = new_hi()
            px = layer.load()
            r, g, b, a = fill
            col = (r, g, b, a)
            for py in range(y_min, y_max + 1):
                yc = py + 0.5
                xs = []
                for i in range(n):
                    x1, y1 = pts[i]
                    x2, y2 = pts[(i + 1) % n]
                    if (y1 <= yc < y2) or (y2 <= yc < y1):
                        xs.append(x1 + (yc - y1) * (x2 - x1) / (y2 - y1))
                xs.sort()
                for k in range(0, len(xs) - 1, 2):
                    x_start = max(0, int(math.ceil(xs[k] - 0.5)))
                    x_end = min(CANVAS_SIZE - 1, int(math.floor(xs[k + 1] - 0.5)))
                    for px_x in range(x_start, x_end + 1):
                        px[px_x, py] = col
            hi_img.alpha_composite(layer)

        def composite_sdf_ring(
            hi_img: Image.Image,
            cx: float,
            cy: float,
            r_outer: float,
            color: tuple[int, int, int, int],
            r_inner: float = 0.0,
        ):
            """Exact subpixel SDF circle/annulus at (x+0.5, y+0.5) for symmetric smooth rims."""
            x0 = max(0, int(math.floor(cx - r_outer - 1.0)))
            x1 = min(CANVAS_SIZE - 1, int(math.ceil(cx + r_outer + 1.0)))
            y0 = max(0, int(math.floor(cy - r_outer - 1.0)))
            y1 = min(CANVAS_SIZE - 1, int(math.ceil(cy + r_outer + 1.0)))
            layer = new_hi()
            px = layer.load()
            cr, cg, cb, ca = color
            for py in range(y0, y1 + 1):
                dy = (py + 0.5) - cy
                for px_x in range(x0, x1 + 1):
                    dist = math.hypot((px_x + 0.5) - cx, dy)
                    cov_out = min(1.0, max(0.0, r_outer + 0.5 - dist))
                    if cov_out <= 0.0:
                        continue
                    if r_inner > 0.0:
                        cov_in = min(1.0, max(0.0, dist - (r_inner - 0.5)))
                        cov = cov_out * cov_in
                    else:
                        cov = cov_out
                    if cov > 0.0:
                        px[px_x, py] = (cr, cg, cb, int(round(ca * cov)))
            hi_img.alpha_composite(layer)

        def composite_capsule_path(
            hi_img: Image.Image,
            segments: list[tuple[tuple[float, float], tuple[float, float]]],
            half_width: float,
            color: tuple[int, int, int, int],
        ):
            """Exact subpixel SDF distance-to-segments polyline for uniform smooth strokes and checks."""
            xs = [p[0] for seg in segments for p in seg]
            ys = [p[1] for seg in segments for p in seg]
            x0 = max(0, int(math.floor(min(xs) - half_width - 1.5)))
            x1 = min(CANVAS_SIZE - 1, int(math.ceil(max(xs) + half_width + 1.5)))
            y0 = max(0, int(math.floor(min(ys) - half_width - 1.5)))
            y1 = min(CANVAS_SIZE - 1, int(math.ceil(max(ys) + half_width + 1.5)))
            layer = new_hi()
            px = layer.load()
            cr, cg, cb, ca = color
            for py in range(y0, y1 + 1):
                yp = py + 0.5
                for px_x in range(x0, x1 + 1):
                    xp = px_x + 0.5
                    min_d = 1e9
                    for (ax, ay), (bx, by) in segments:
                        vx, vy = bx - ax, by - ay
                        denom = vx * vx + vy * vy
                        t = 0.0 if denom == 0.0 else max(0.0, min(1.0, ((xp - ax) * vx + (yp - ay) * vy) / denom))
                        d_seg = math.hypot(xp - (ax + t * vx), yp - (ay + t * vy))
                        if d_seg < min_d:
                            min_d = d_seg
                    cov = min(1.0, max(0.0, half_width + 0.5 - min_d))
                    if cov > 0.0:
                        px[px_x, py] = (cr, cg, cb, int(round(ca * cov)))
            hi_img.alpha_composite(layer)

        def star_pts(cx: float, cy: float, outer_r: float, inner_r: float) -> list[tuple[float, float]]:
            pts = []
            for i in range(10):
                angle = -math.pi / 2.0 + i * math.pi / 5.0
                r = outer_r if i % 2 == 0 else inner_r
                pts.append((cx + r * math.cos(angle), cy + r * math.sin(angle)))
            return pts

        def sym_shield_fill(hi_img: Image.Image, outline_col, fill_col):
            outer = [(C, 4.0), (54.0, 12.5), (54.0, 33.0), (C, 59.0), (10.0, 33.0), (10.0, 12.5)]
            inner = [(C, 8.5), (50.0, 15.5), (50.0, 31.5), (C, 53.5), (14.0, 31.5), (14.0, 15.5)]
            composite_poly(hi_img, outer, outline_col)
            composite_poly(hi_img, inner, fill_col)

        # Shared 4x "+" badge overlay with subtle white knockout rim and crisp centered cross.
        badge_hi = new_hi()
        composite_sdf_ring(badge_hi, 48.5, 48.5, 16.0, (255, 255, 255, 235))
        composite_sdf_ring(badge_hi, 48.5, 48.5, 13.8, (2, 132, 199, 255))
        bd = ImageDraw.Draw(badge_hi)
        bd.rectangle([47, 42, 50, 55], fill=(255, 255, 255, 255))
        bd.rectangle([42, 47, 55, 50], fill=(255, 255, 255, 255))
        plus_badge_16 = finish(badge_hi)

        def add_plus_badge(base_img: Image.Image) -> Image.Image:
            return Image.alpha_composite(base_img, plus_badge_16)

        # Palette constants
        SKY = (2, 132, 199, 255)
        SKY_DARK = (3, 105, 161, 255)
        SKY_MID = (14, 165, 233, 255)
        SKY_SOFT = (224, 242, 254, 255)
        SKY_TINT = (240, 249, 255, 255)
        SKY_BG = (186, 230, 253, 255)
        SLATE = (71, 85, 105, 255)
        SLATE_MUTED = (100, 116, 139, 255)
        SLATE_SEP = (120, 132, 150, 255)
        SLATE_LIGHT = (148, 163, 184, 255)
        SLATE_TINT = (241, 245, 249, 255)
        GREEN_DEEP = (4, 120, 87, 255)
        FOREST_GREEN = (21, 128, 61, 255)
        GREEN_TINT = (236, 253, 245, 255)
        INDIGO = (99, 102, 241, 255)
        INDIGO_TINT = (238, 242, 255, 255)
        AMBER = (245, 158, 11, 255)
        AMBER_BROWN = (180, 83, 9, 255)
        AMBER_CREAM = (255, 251, 235, 255)
        GOLD = (234, 179, 8, 255)
        RED = (239, 68, 68, 255)
        RED_DARK = (185, 28, 28, 255)
        RED_TINT = (254, 242, 242, 255)
        PURPLE = (139, 92, 246, 255)
        PURPLE_TINT = (245, 243, 255, 255)
        PURPLE_FRONT = (237, 233, 254, 255)
        WHITE = (255, 255, 255, 255)

        # 1. tab (Ribbon tab shape distinct from open_file)
        im = new_hi()
        composite_poly(im, [(8.0, 12.0), (27.5, 12.0), (34.0, 20.0), (56.0, 20.0), (56.0, 56.0), (8.0, 56.0)], SKY_DARK)
        composite_poly(im, [(12.0, 16.0), (25.5, 16.0), (32.0, 24.0), (52.0, 24.0), (52.0, 52.0), (12.0, 52.0)], SKY_SOFT)
        ImageDraw.Draw(im).rectangle([12, 16, 25, 19], fill=SKY)
        icons["tab"] = finish(im)

        # 2. tab_builtin (Built-in Office tab: crisp 2x2 grid centered in 12x12 frame)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 2, 13, 13), radius=6, fill=SLATE_TINT, outline=SLATE, width=S)
        for bx in (4, 9):
            for by in (4, 9):
                d.rectangle(box4(bx, by, bx + 2, by + 2), fill=SLATE)
        icons["tab_builtin"] = finish(im)

        # 3. group (Ribbon group container with crisp shaded header band)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 2, 13, 13), radius=6, fill=SKY_TINT, outline=SKY, width=S)
        d.rectangle([12, 12, 51, 21], fill=SKY_SOFT)
        d.rectangle([8, 22, 55, 25], fill=SKY)
        icons["group"] = finish(im)

        # 4. button (Solid rounded command pill with centered icon + dual label bars)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 3, 13, 12), radius=8, fill=SKY)
        d.rounded_rectangle(box4(4, 6, 7, 9), radius=3, fill=WHITE)
        d.rectangle(box4(9, 6, 11, 6), fill=WHITE)
        d.rectangle(box4(9, 9, 11, 9), fill=WHITE)
        icons["button"] = finish(im)

        # 5. dropdown (Combo control with centered bar and crisp downward chevron)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 3, 13, 12), radius=8, fill=WHITE, outline=SKY, width=S)
        d.rectangle(box4(4, 7, 7, 8), fill=SLATE_MUTED)
        composite_poly(im, [(36.0, 26.0), (48.0, 26.0), (42.0, 38.0)], SKY)
        icons["dropdown"] = finish(im)

        # 6. editbox (Text field with vertically centered I-beam caret)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 3, 13, 12), radius=8, fill=WHITE, outline=SLATE, width=S)
        d.rectangle([22, 20, 25, 43], fill=SKY)
        d.rectangle([18, 20, 29, 23], fill=SKY)
        d.rectangle([18, 40, 29, 43], fill=SKY)
        d.rectangle(box4(8, 7, 11, 8), fill=SLATE_LIGHT)
        icons["editbox"] = finish(im)

        # 7. menu (Dropdown list panel with pixel-snapped crisp items and tucked submenu chevron)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 2, 13, 13), radius=6, fill=WHITE, outline=SLATE, width=S)
        d.rectangle(box4(4, 4, 8, 4), fill=SKY)
        d.rectangle(box4(4, 7, 8, 7), fill=SLATE)
        d.rectangle(box4(4, 10, 8, 10), fill=SLATE)
        composite_poly(im, [(39.0, 25.0), (47.0, 32.0), (39.0, 39.0)], SKY)
        icons["menu"] = finish(im)

        # 8. checkbox (Emerald checkbox control centered at 7.5, 7.5)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(2, 2, 13, 13), radius=8, fill=GREEN_TINT, outline=GREEN_DEEP, width=S)
        composite_capsule_path(im, [((18.5, 32.5), (27.5, 41.5)), ((27.5, 41.5), (45.0, 22.0))], 3.2, GREEN_DEEP)
        icons["checkbox"] = finish(im)

        # 9. togglebutton (Symmetric stadium pill with smooth circular knob)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(2, 4, 13, 11), radius=15, fill=INDIGO_TINT, outline=INDIGO, width=S)
        composite_sdf_ring(im, 42.0, C, 9.6, INDIGO)
        icons["togglebutton"] = finish(im)

        # 10. separator (Centered 2px vertical divider bar)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(7, 2, 8, 13), radius=4, fill=SLATE_SEP)
        icons["separator"] = finish(im)

        # 11. item (Centered 6x6 smooth AA circle dot)
        im = new_hi()
        composite_sdf_ring(im, C, C, 12.0, SKY)
        icons["item"] = finish(im)

        # 12. rename (Crisp 45-degree pencil with distinct collar)
        im = new_hi()
        composite_poly(im, [(11.0, 53.0), (16.0, 37.5), (43.5, 10.0), (54.0, 20.5), (26.5, 48.0)], SKY)
        composite_poly(im, [(11.0, 53.0), (16.0, 37.5), (26.5, 48.0)], SKY_MID)
        composite_poly(im, [(38.5, 15.0), (43.5, 10.0), (54.0, 20.5), (49.0, 25.5)], SKY_DARK)
        icons["rename"] = finish(im)

        # 13. macro (Crisp smooth amber lightning bolt with high-contrast contour)
        im = new_hi()
        bolt_pts = [(38.0, 8.0), (16.5, 34.0), (29.5, 34.0), (25.0, 56.0), (47.5, 28.0), (34.0, 28.0)]
        bolt_edges = [(bolt_pts[i], bolt_pts[(i + 1) % len(bolt_pts)]) for i in range(len(bolt_pts))]
        composite_capsule_path(im, bolt_edges, 2.2, AMBER_BROWN)
        composite_poly(im, bolt_pts, AMBER)
        icons["macro"] = finish(im)

        # 14. manage_items (Crisp uniform pixel-snapped 3-row bulleted list)
        im = new_hi()
        d = ImageDraw.Draw(im)
        for row_y in (3, 7, 11):
            cy = row_y * S + 2.0
            composite_sdf_ring(im, 14.0, cy, 4.8, SKY)
            d.rectangle(box4(6, row_y, 13, row_y), fill=SLATE)
        icons["manage_items"] = finish(im)

        # 15. size (Symmetric horizontal ruler with 4 crisp vertical ticks)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 4, 13, 11), radius=4, fill=SLATE_TINT, outline=SLATE, width=S)
        for tx, ty_end in ((4, 7), (6, 8), (9, 8), (11, 7)):
            d.rectangle([tx * S, 16, tx * S + 3, ty_end * S + 3], fill=SLATE)
        icons["size"] = finish(im)

        # 16. eye (Symmetric almond eye with transparent sclera centered at 32.0, 32.0)
        im = new_hi()
        top_outer, bot_outer = [], []
        top_inner, bot_inner = [], []
        steps = 28
        for i in range(steps + 1):
            t = i / steps
            xo = 7.0 + 50.0 * t
            ao = math.sin(math.pi * t) ** 0.85
            top_outer.append((xo, C - 17.5 * ao))
            bot_outer.append((xo, C + 17.5 * ao))
            xi = 14.0 + 36.0 * t
            ai = math.sin(math.pi * t) ** 0.85
            top_inner.append((xi, C - 11.5 * ai))
            bot_inner.append((xi, C + 11.5 * ai))
        eye_ring = top_outer + list(reversed(bot_outer[1:-1]))
        eye_hole = top_inner + list(reversed(bot_inner[1:-1]))
        ring_mask = new_hi()
        composite_poly(ring_mask, eye_ring, SKY)
        hole_mask = new_hi()
        composite_poly(hole_mask, eye_hole, (0, 0, 0, 255))
        rm_px, hm_px = ring_mask.load(), hole_mask.load()
        for py in range(CANVAS_SIZE):
            for px_x in range(CANVAS_SIZE):
                a_out = rm_px[px_x, py][3]
                if a_out:
                    a_cut = hm_px[px_x, py][3]
                    a_final = a_out * (255 - a_cut) // 255
                    rm_px[px_x, py] = (SKY[0], SKY[1], SKY[2], a_final)
        im.alpha_composite(ring_mask)
        composite_sdf_ring(im, C, C, 7.6, SKY)
        icons["eye"] = finish(im)

        # 17. star (Mathematically symmetric 5-pointed star)
        im = new_hi()
        composite_poly(im, star_pts(C, 34.0, 26.5, 11.2), GOLD)
        icons["star"] = finish(im)

        # 18. search (Smooth magnifying lens + seamless rounded handle)
        im = new_hi()
        composite_capsule_path(im, [((34.0, 34.0), (53.5, 53.5))], 3.2, SKY)
        composite_sdf_ring(im, 25.5, 25.5, 16.0, SKY, r_inner=10.0)
        icons["search"] = finish(im)

        # 19. image (Centered picture frame with smooth sun and mountain peaks)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(2, 2, 13, 13), radius=6, fill=GREEN_TINT, outline=GREEN_DEEP, width=S)
        composite_sdf_ring(im, 20.0, 20.5, 4.8, AMBER_BROWN)
        composite_poly(im, [(12.0, 52.0), (26.0, 29.0), (36.5, 41.5), (43.5, 33.0), (52.0, 52.0)], GREEN_DEEP)
        icons["image"] = finish(im)

        # 20. clear (Smooth circular prohibited ring with bounded slash)
        im = new_hi()
        composite_sdf_ring(im, C, C, 24.0, RED_DARK, r_inner=17.5)
        composite_capsule_path(im, [((18.0, 18.0), (46.0, 46.0))], 3.2, RED_DARK)
        icons["clear"] = finish(im)

        # 21. id (Clean angled identifier tag + hollow punch hole)
        im = new_hi()
        composite_poly(im, [(8.0, 34.5), (30.0, 10.0), (54.0, 10.0), (54.0, 34.5), (30.0, 55.0)], SLATE)
        composite_poly(im, [(13.5, 34.5), (32.0, 14.0), (50.0, 14.0), (50.0, 32.5), (30.0, 50.0)], SLATE_TINT)
        composite_sdf_ring(im, 42.5, 21.5, 4.2, SLATE)
        icons["id"] = finish(im)

        # 22. position (Strictly symmetric map pin centered at 32.0)
        im = new_hi()
        composite_sdf_ring(im, C, 24.5, 16.0, SKY_SOFT)
        composite_sdf_ring(im, C, 24.5, 16.0, SKY, r_inner=11.5)
        composite_sdf_ring(im, C, 24.5, 5.2, SKY)
        ImageDraw.Draw(im).rectangle([28, 40, 35, 54], fill=SKY)
        composite_poly(im, [(28.0, 54.0), (36.0, 54.0), (C, 60.0)], SKY)
        icons["position"] = finish(im)

        # 23-24. move_up / move_down (Strictly symmetric arrows centered at 32.0)
        def make_move_arrow(up: bool) -> Image.Image:
            hi = new_hi()
            if up:
                composite_poly(hi, [(C, 8.0), (12.0, 32.0), (52.0, 32.0)], SKY)
                ImageDraw.Draw(hi).rectangle([24, 32, 39, 55], fill=SKY)
            else:
                composite_poly(hi, [(C, 56.0), (12.0, 32.0), (52.0, 32.0)], SKY)
                ImageDraw.Draw(hi).rectangle([24, 8, 39, 31], fill=SKY)
            return finish(hi)

        icons["move_up"] = make_move_arrow(True)
        icons["move_down"] = make_move_arrow(False)

        # 25. delete (Symmetric trash bin centered at 32.0)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(6, 2, 9, 4), radius=2, outline=RED_DARK, width=S)
        d.rounded_rectangle(box4(3, 5, 12, 13), radius=4, fill=RED_TINT, outline=RED_DARK, width=S)
        d.rounded_rectangle(box4(2, 4, 13, 4), radius=2, fill=RED_DARK)
        d.rectangle(box4(6, 7, 6, 11), fill=RED_DARK)
        d.rectangle(box4(9, 7, 9, 11), fill=RED_DARK)
        icons["delete"] = finish(im)

        # 26. jump_xml (Crisp XML card with legible </> brackets)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(2, 2, 13, 13), radius=6, fill=SKY_TINT, outline=SKY, width=S)
        composite_capsule_path(im, [((25.0, 24.5), (17.5, C)), ((17.5, C), (25.0, 39.5))], 2.0, SKY)
        composite_capsule_path(im, [((39.0, 24.5), (46.5, C)), ((46.5, C), (39.0, 39.5))], 2.0, SKY)
        composite_capsule_path(im, [((34.5, 21.0), (29.5, 43.0))], 2.0, SKY_DARK)
        icons["jump_xml"] = finish(im)

        # 27. shield (Symmetric preserved commands shield)
        im = new_hi()
        sym_shield_fill(im, SKY, SKY_SOFT)
        ImageDraw.Draw(im).rectangle([30, 12, 33, 50], fill=SKY)
        icons["shield"] = finish(im)

        # 28. qat (Symmetric toolbar strip with crisp high-contrast gold star)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(2, 5, 13, 10), radius=4, fill=AMBER_CREAM, outline=SLATE_MUTED, width=S)
        composite_poly(im, star_pts(C, 33.5, 22.0, 9.6), AMBER)
        icons["qat"] = finish(im)

        # 29. contextual (Stacked purple contextual tabs with smooth slanted steps)
        im = new_hi()
        composite_poly(im, [(8.0, 20.0), (24.0, 20.0), (31.0, 27.0), (48.0, 27.0), (48.0, 56.0), (8.0, 56.0)], PURPLE)
        composite_poly(im, [(12.0, 24.0), (22.0, 24.0), (29.0, 31.0), (44.0, 31.0), (44.0, 52.0), (12.0, 52.0)], PURPLE_TINT)
        composite_poly(im, [(20.0, 9.0), (36.0, 9.0), (43.0, 16.0), (56.0, 16.0), (56.0, 44.0), (20.0, 44.0)], PURPLE)
        composite_poly(im, [(24.0, 13.0), (34.0, 13.0), (41.0, 20.0), (52.0, 20.0), (52.0, 40.0), (24.0, 40.0)], PURPLE_FRONT)
        icons["contextual"] = finish(im)

        # 30. backstage (Backstage file page layout)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 2, 13, 13), radius=6, fill=SKY_SOFT, outline=SKY_MID, width=S)
        d.rounded_rectangle(box4(4, 4, 6, 6), radius=2, fill=SKY_MID)
        d.rectangle(box4(4, 9, 11, 9), fill=SKY_MID)
        d.rectangle(box4(4, 11, 9, 11), fill=SKY_MID)
        icons["backstage"] = finish(im)

        # 31. open_file (Open folder distinct from Ribbon tab)
        im = new_hi()
        composite_poly(im, [(8.0, 12.0), (24.0, 12.0), (30.0, 19.0), (50.0, 19.0), (50.0, 52.0), (8.0, 52.0)], SKY)
        composite_poly(im, [(12.0, 16.0), (22.0, 16.0), (28.0, 23.0), (46.0, 23.0), (46.0, 48.0), (12.0, 48.0)], SKY_BG)
        composite_poly(im, [(14.0, 26.0), (56.0, 26.0), (50.0, 52.0), (8.0, 52.0)], SKY)
        composite_poly(im, [(17.5, 30.0), (51.0, 30.0), (46.5, 48.0), (13.0, 48.0)], SKY_SOFT)
        icons["open_file"] = finish(im)

        # 32. save (High-contrast crisp white floppy disk with forest-green cutouts for CTA)
        im = new_hi()
        d = ImageDraw.Draw(im)
        composite_poly(im, [(8.0, 8.0), (44.0, 8.0), (56.0, 20.0), (56.0, 56.0), (8.0, 56.0)], WHITE)
        d.rectangle([18, 12, 39, 25], fill=FOREST_GREEN)
        d.rectangle([30, 14, 36, 23], fill=GREEN_TINT)
        d.rounded_rectangle([16, 33, 47, 51], radius=3, fill=GREEN_TINT)
        d.rectangle([20, 38, 43, 41], fill=FOREST_GREEN)
        d.rectangle([20, 44, 38, 47], fill=FOREST_GREEN)
        icons["save"] = finish(im)

        # 33. clean_ui (Crisp red sweeping broom matching delete icon palette)
        im = new_hi()
        composite_capsule_path(im, [((49.0, 11.0), (36.0, 24.0))], 3.0, RED_DARK)
        composite_poly(im, [(28.0, 18.0), (46.0, 36.0), (41.0, 41.0), (23.0, 23.0)], RED_DARK)
        composite_poly(im, [(23.0, 23.0), (41.0, 41.0), (26.0, 55.0), (21.0, 50.0), (18.0, 52.0), (14.0, 48.0), (16.0, 45.0), (10.0, 39.0)], RED_DARK)
        composite_poly(im, [(24.5, 28.0), (36.5, 40.0), (25.5, 50.5), (14.5, 39.5)], RED_TINT)
        composite_capsule_path(im, [((18.0, 44.5), (25.5, 37.0)), ((22.5, 49.0), (30.0, 41.5))], 1.4, RED)
        icons["clean_ui"] = finish(im)

        # 34. sync (Smooth circular refresh arc + crisp arrow head)
        im = new_hi()
        segs = []
        start_a = math.radians(42.0)
        end_a = math.radians(312.0)
        n_segs = 32
        pts_arc = [
            (C + 20.0 * math.cos(start_a + (end_a - start_a) * i / n_segs), C + 20.0 * math.sin(start_a + (end_a - start_a) * i / n_segs))
            for i in range(n_segs + 1)
        ]
        for i in range(n_segs):
            segs.append((pts_arc[i], pts_arc[i + 1]))
        composite_capsule_path(im, segs, 3.2, SKY)
        composite_poly(im, [(40.0, 23.0), (55.0, 23.0), (53.0, 8.0)], SKY)
        icons["sync"] = finish(im)

        # 35. validate (Symmetric emerald shield + crisp deep-emerald checkmark)
        im = new_hi()
        sym_shield_fill(im, GREEN_DEEP, GREEN_TINT)
        composite_capsule_path(im, [((20.5, 32.5), (28.5, 40.5)), ((28.5, 40.5), (44.0, 23.0))], 3.0, GREEN_DEEP)
        icons["validate"] = finish(im)

        # 36. format_xml (Indented lines representing formatted XML document)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rectangle(box4(2, 3, 13, 4), fill=SLATE)
        d.rectangle(box4(5, 7, 13, 8), fill=SKY)
        d.rectangle(box4(7, 11, 13, 12), fill=SLATE_MUTED)
        icons["format_xml"] = finish(im)

        # 37. copy (Dual document sheets cleanly spaced inside 2..13)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(5, 4, 13, 13), radius=4, fill=SKY_TINT, outline=SKY, width=S)
        composite_poly(im, [(8.0, 8.0), (35.0, 8.0), (44.0, 17.0), (44.0, 48.0), (8.0, 48.0)], SLATE)
        composite_poly(im, [(12.0, 12.0), (33.5, 12.0), (40.0, 18.5), (40.0, 44.0), (12.0, 44.0)], WHITE)
        icons["copy"] = finish(im)

        # 38. supertip (Smooth speech bubble with clean outlined tail + pixel-snapped lines)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 2, 13, 10), radius=8, fill=SKY_TINT, outline=SKY, width=S)
        composite_poly(im, [(15.0, 40.0), (15.0, 56.0), (33.0, 40.0)], SKY)
        composite_poly(im, [(19.0, 39.0), (19.0, 47.0), (28.0, 39.0)], SKY_TINT)
        d.rectangle(box4(4, 5, 10, 5), fill=SLATE_MUTED)
        d.rectangle(box4(4, 7, 8, 7), fill=SLATE_MUTED)
        icons["supertip"] = finish(im)

        # 40. vba_scan (Centered circular badge + sharp amber bolt)
        im = new_hi()
        composite_sdf_ring(im, C, C, 24.0, SKY_SOFT)
        composite_sdf_ring(im, C, C, 24.0, SKY, r_inner=20.0)
        composite_poly(im, [(35.5, 13.5), (19.5, 33.5), (30.5, 33.5), (26.5, 50.5), (44.0, 29.5), (33.0, 29.5)], AMBER_BROWN)
        icons["vba_scan"] = finish(im)

        # 41. tick (Standalone crisp sky-blue checkmark)
        im = new_hi()
        composite_capsule_path(im, [((12.5, 32.0), (26.0, 45.5)), ((26.0, 45.5), (51.5, 18.0))], 3.6, SKY)
        icons["tick"] = finish(im)

        # 42-43. check_on / check_off (Symmetric 10x10 menu checkbox toggles)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(3, 3, 12, 12), radius=6, fill=SKY_SOFT, outline=SKY, width=S)
        composite_capsule_path(im, [((19.5, 31.5), (27.5, 39.5)), ((27.5, 39.5), (43.5, 22.5))], 3.0, SKY_DARK)
        icons["check_on"] = finish(im)

        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(3, 3, 12, 12), radius=6, fill=WHITE, outline=SLATE_LIGHT, width=S)
        icons["check_off"] = finish(im)

        # 44-45. radio_on / radio_off (Symmetric 10x10 menu radio circles)
        im = new_hi()
        composite_sdf_ring(im, C, C, 20.0, SKY_SOFT)
        composite_sdf_ring(im, C, C, 20.0, SKY, r_inner=16.0)
        composite_sdf_ring(im, C, C, 9.6, SKY_DARK)
        icons["radio_on"] = finish(im)

        im = new_hi()
        composite_sdf_ring(im, C, C, 20.0, WHITE)
        composite_sdf_ring(im, C, C, 20.0, SLATE_LIGHT, r_inner=16.0)
        icons["radio_off"] = finish(im)

        # 46. macro_ok (Crisp emerald circle with bold white checkmark ✔)
        im = new_hi()
        composite_sdf_ring(im, C, C, 22.0, FOREST_GREEN)
        composite_capsule_path(im, [((18.0, 32.5), (27.0, 42.0)), ((27.0, 42.0), (45.0, 21.0))], 3.2, WHITE)
        icons["macro_ok"] = finish(im)

        # 47. macro_warn (Crisp amber warning triangle with bold dark exclamation ⚠)
        im = new_hi()
        composite_poly(im, [(C, 10.0), (54.0, 52.0), (10.0, 52.0)], AMBER)
        composite_capsule_path(im, [((C, 24.0), (C, 37.0))], 2.6, (50, 40, 10, 255))
        composite_sdf_ring(im, C, 45.0, 3.2, (50, 40, 10, 255))
        icons["macro_warn"] = finish(im)

        # 48. macro_err (Crisp crimson red circle with bold white cross ✕)
        im = new_hi()
        composite_sdf_ring(im, C, C, 22.0, RED)
        composite_capsule_path(im, [((20.0, 20.0), (44.0, 44.0))], 3.0, WHITE)
        composite_capsule_path(im, [((44.0, 20.0), (20.0, 44.0))], 3.0, WHITE)
        icons["macro_err"] = finish(im)

        # 49. macro_link (Crisp sky-blue soft circle with centered white plus +)
        im = new_hi()
        composite_sdf_ring(im, C, C, 22.0, SKY)
        composite_capsule_path(im, [((19.0, C), (45.0, C))], 3.0, WHITE)
        composite_capsule_path(im, [((C, 19.0), (C, 45.0))], 3.0, WHITE)
        icons["macro_link"] = finish(im)

        # 50. macro_pending (Crisp indigo/cyan circular badge with sharp lightning bolt ⚡)
        im = new_hi()
        composite_sdf_ring(im, C, C, 22.0, SKY_DARK)
        composite_poly(im, [(35.5, 13.5), (19.5, 33.5), (30.5, 33.5), (26.5, 50.5), (44.0, 29.5), (33.0, 29.5)], WHITE)
        icons["macro_pending"] = finish(im)

        # 46-47. insert_after / insert_before (Strictly vertically centered at y=32.0)
        def make_insert_arrow(after: bool) -> Image.Image:
            hi = new_hi()
            draw = ImageDraw.Draw(hi)
            if after:
                draw.rounded_rectangle(box4(2, 3, 3, 12), radius=2, fill=SLATE)
                draw.rectangle([20, 28, 41, 35], fill=SKY)
                composite_poly(hi, [(40.0, 17.0), (56.0, C), (40.0, 47.0)], SKY)
            else:
                draw.rounded_rectangle(box4(12, 3, 13, 12), radius=2, fill=SLATE)
                draw.rectangle([22, 28, 43, 35], fill=SKY)
                composite_poly(hi, [(24.0, 17.0), (8.0, C), (24.0, 47.0)], SKY)
            return finish(hi)

        icons["insert_after"] = make_insert_arrow(True)
        icons["insert_before"] = make_insert_arrow(False)

        # 49-50. Solid Treeview expand/collapse triangle indicators (centered in 16x16)
        # Expand / collapse arrows: a bit larger and darker than other glyphs so they read as
        # clickable; the *_hover variants (Sky) are shown by the tree's hover overlay.
        arrow_right = [(18.0, 13.0), (46.0, C), (18.0, 51.0)]
        arrow_down = [(13.0, 18.0), (51.0, 18.0), (C, 46.0)]
        for suffix, color in (("", (51, 65, 85, 255)), ("_hover", SKY_DARK)):
            im = new_hi()
            composite_poly(im, arrow_right, color)
            icons[f"tree_arrow_right{suffix}"] = finish(im)
            im = new_hi()
            composite_poly(im, arrow_down, color)
            icons[f"tree_arrow_down{suffix}"] = finish(im)

        # Add Plus items
        for base in ("tab", "group", "button", "dropdown", "editbox", "separator"):
            icons[f"add_{base}"] = add_plus_badge(icons[base])

        return icons
