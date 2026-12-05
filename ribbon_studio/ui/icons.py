"""
Unified pixel-perfect vector PNG icon vault with full alpha transparency across all UI & DPI sizes.
Every icon follows a single Fluent Duotone Outline style (1-step semantic stroke + soft tinted fill)
drawn from 4x supersampled vector primitives in a 0..64 design space.
"""

import math
import tkinter as tk
from PIL import Image, ImageDraw, ImageTk


class UIIconVault:
    """Generates and caches crisp 4x-supersampled vector PNG icons across all UI & DPI sizes."""

    STANDARD_SIZES: tuple[int, ...] = (16, 20, 24, 32, 48, 64)
    _images: dict[int, dict] = {}
    _disabled_images: dict[int, dict] = {}
    _photos: dict[int, dict] = {}
    _photos_root: dict[int, object] = {}
    _disabled_photos: dict[int, dict] = {}
    _disabled_photos_root: dict[int, object] = {}

    @staticmethod
    def _dim_image(img: Image.Image) -> Image.Image:
        """Create a soft slate-tinted translucent disabled variant without jagged stippling."""
        dimmed = img.copy()
        px = dimmed.load()
        w, h = dimmed.size
        for y in range(h):
            for x in range(w):
                r, g, b, a = px[x, y]
                if a:
                    lum = int(round(0.299 * r + 0.587 * g + 0.114 * b))
                    slate_r = int(round(lum * 0.65 + 148 * 0.35))
                    slate_g = int(round(lum * 0.65 + 163 * 0.35))
                    slate_b = int(round(lum * 0.65 + 184 * 0.35))
                    nr = int(round(slate_r * 0.70 + r * 0.30))
                    ng = int(round(slate_g * 0.70 + g * 0.30))
                    nb = int(round(slate_b * 0.70 + b * 0.30))
                    px[x, y] = (nr, ng, nb, int(round(a * 0.44)))
        return dimmed

    @classmethod
    def get_images(cls, size: int = 16) -> dict:
        """PIL images of every icon at `size` px (generated once per size)."""
        if size not in cls._images:
            cls._images[size] = cls._generate_images(size)
        return cls._images[size]

    @classmethod
    def get_disabled_images(cls, size: int = 16) -> dict:
        """Soft translucent/muted PIL images for disabled menu & toolbar states."""
        if size not in cls._disabled_images:
            cls._disabled_images[size] = {
                k: cls._dim_image(img) for k, img in cls.get_images(size).items()
            }
        return cls._disabled_images[size]

    @classmethod
    def _resolve_photo_cache(
        cls,
        size: int,
        images: dict,
        cache: dict[int, dict],
        root_cache: dict[int, object],
        master=None,
    ) -> dict:
        photos = cache.get(size)
        if master is not None and hasattr(master, "_root"):
            active_root = master._root()
        elif master is not None:
            active_root = master
        else:
            active_root = getattr(tk, "_default_root", None)
        cache_valid = photos is not None and root_cache.get(size) is active_root
        if cache_valid and photos:
            try:
                next(iter(photos.values())).width()
            except Exception:
                cache_valid = False

        if not cache_valid:
            if active_root is not None:
                photos = {k: ImageTk.PhotoImage(img, master=active_root) for k, img in images.items()}
            else:
                photos = {k: ImageTk.PhotoImage(img) for k, img in images.items()}
            cache[size] = photos
            root_cache[size] = active_root
        return photos

    @classmethod
    def get_photos(cls, size: int = 16, master=None) -> dict:
        return cls._resolve_photo_cache(
            size, cls.get_images(size), cls._photos, cls._photos_root, master=master
        )

    @classmethod
    def get_disabled_photos(cls, size: int = 16, master=None) -> dict:
        return cls._resolve_photo_cache(
            size,
            cls.get_disabled_images(size),
            cls._disabled_photos,
            cls._disabled_photos_root,
            master=master,
        )

    @classmethod
    def get(cls, name: str):
        return cls.get_photos().get(name)

    @classmethod
    def _generate_images(cls, size: int = 16) -> dict:
        icons: dict[str, Image.Image] = {}
        size = max(8, int(size))
        S = 4
        CANVAS_SIZE = size * S  # True 4x SSAA canvas for EVERY requested output size
        K = CANVAS_SIZE / 64.0  # Scale factor from 0..64 design space -> 0..CANVAS_SIZE
        C = 32.0  # Design-space center
        STROKE_PX = max(1, size // 16)  # Crisp 1px@16..24, 2px@32, 3px@48, 4px@64
        STROKE_HI = STROKE_PX * S
        STROKE_64 = 64.0 * STROKE_PX / size  # Matching vector outline width in 0..64 space
        HALF_STROKE_64 = STROKE_64 * 0.5

        def new_hi() -> Image.Image:
            return Image.new("RGBA", (CANVAS_SIZE, CANVAS_SIZE), (0, 0, 0, 0))

        def finish(hi_img: Image.Image) -> Image.Image:
            # CANVAS_SIZE == size * 4 always, so BOX averages exact 4x4 subpixel blocks cleanly.
            return hi_img.resize((size, size), Image.Resampling.BOX)

        def snap_lo(v: float) -> int:
            return max(0, min(size - 1, int(v * size / 16.0 + 0.5)))

        def box4(x0: int, y0: int, x1: int, y1: int) -> list[int]:
            """Convert inclusive 16x16 pixel bounds to mirror-safe, pixel-snapped 4x subpixel bounds."""
            px0 = snap_lo(x0)
            py0 = snap_lo(y0)
            px1 = max(px0 + 1, size - snap_lo(15.0 - x1))
            py1 = max(py0 + 1, size - snap_lo(15.0 - y1))
            return [px0 * S, py0 * S, px1 * S - 1, py1 * S - 1]

        def px_box64(x0: float, y0: float, x1: float, y1: float) -> list[int]:
            """Snap inclusive 0..64 rectangle bounds to exact output pixel grid for zero-blur edges."""
            px0 = max(0, min(size - 1, int(round(x0 * size / 64.0))))
            py0 = max(0, min(size - 1, int(round(y0 * size / 64.0))))
            px1 = max(px0 + 1, min(size, int(round((x1 + 1.0) * size / 64.0))))
            py1 = max(py0 + 1, min(size, int(round((y1 + 1.0) * size / 64.0))))
            return [px0 * S, py0 * S, px1 * S - 1, py1 * S - 1]

        def sbox(x0: int, y0: int, x1: int, y1: int) -> list[int]:
            """Scale inclusive 0..64 Pillow rectangle bounds cleanly to CANVAS_SIZE."""
            lx = max(0, min(CANVAS_SIZE - 1, int(round(x0 * K))))
            ty = max(0, min(CANVAS_SIZE - 1, int(round(y0 * K))))
            rx = max(lx + 1, CANVAS_SIZE - int(round((63 - x1) * K)) - 1)
            by = max(ty + 1, CANVAS_SIZE - int(round((63 - y1) * K)) - 1)
            return [lx, ty, rx, by]

        def rad(r64: float) -> int:
            return max(1, int(round(r64 * K)))

        def composite_poly(hi_img: Image.Image, pts: list[tuple[float, float]], fill: tuple[int, int, int, int]) -> None:
            """Exact scanline polygon fill in scaled 0..64 design space at subpixel centers."""
            n = len(pts)
            if n < 3:
                return
            spts = [(px_x * K, px_y * K) for px_x, px_y in pts]
            ys = [p[1] for p in spts]
            y_min = max(0, int(math.floor(min(ys))))
            y_max = min(CANVAS_SIZE - 1, int(math.ceil(max(ys))))
            layer = new_hi()
            px = layer.load()
            col = fill
            for py in range(y_min, y_max + 1):
                yc = py + 0.5
                xs = []
                for i in range(n):
                    x1, y1 = spts[i]
                    x2, y2 = spts[(i + 1) % n]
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
        ) -> None:
            """Exact subpixel SDF circle/annulus in scaled 0..64 design space."""
            scx, scy = cx * K, cy * K
            sr_out, sr_in = r_outer * K, r_inner * K
            x0 = max(0, int(math.floor(scx - sr_out - 1.0)))
            x1 = min(CANVAS_SIZE - 1, int(math.ceil(scx + sr_out + 1.0)))
            y0 = max(0, int(math.floor(scy - sr_out - 1.0)))
            y1 = min(CANVAS_SIZE - 1, int(math.ceil(scy + sr_out + 1.0)))
            layer = new_hi()
            px = layer.load()
            cr, cg, cb, ca = color
            for py in range(y0, y1 + 1):
                dy = (py + 0.5) - scy
                for px_x in range(x0, x1 + 1):
                    dist = math.hypot((px_x + 0.5) - scx, dy)
                    cov_out = min(1.0, max(0.0, sr_out + 0.5 - dist))
                    if cov_out <= 0.0:
                        continue
                    if sr_in > 0.0:
                        cov_in = min(1.0, max(0.0, dist - (sr_in - 0.5)))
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
        ) -> None:
            """Exact subpixel SDF distance-to-segments polyline in scaled 0..64 design space."""
            if not segments:
                return
            ssegs = [((ax * K, ay * K), (bx * K, by * K)) for (ax, ay), (bx, by) in segments]
            shw = half_width * K
            pad_lim = shw + 0.5
            xs = [p[0] for seg in ssegs for p in seg]
            ys = [p[1] for seg in ssegs for p in seg]
            x0 = max(0, int(math.floor(min(xs) - shw - 1.5)))
            x1 = min(CANVAS_SIZE - 1, int(math.ceil(max(xs) + shw + 1.5)))
            y0 = max(0, int(math.floor(min(ys) - shw - 1.5)))
            y1 = min(CANVAS_SIZE - 1, int(math.ceil(max(ys) + shw + 1.5)))
            bw = x1 - x0 + 1
            bh = y1 - y0 + 1
            if bw <= 0 or bh <= 0:
                return
            best_cov = [0.0] * (bw * bh)
            for (ax, ay), (bx, by) in ssegs:
                vx, vy = bx - ax, by - ay
                denom = vx * vx + vy * vy
                inv_denom = 1.0 / denom if denom else 0.0
                sx0 = max(x0, int(math.floor(min(ax, bx) - pad_lim - 1.0)))
                sx1 = min(x1, int(math.ceil(max(ax, bx) + pad_lim + 1.0)))
                sy0 = max(y0, int(math.floor(min(ay, by) - pad_lim - 1.0)))
                sy1 = min(y1, int(math.ceil(max(ay, by) + pad_lim + 1.0)))
                for py in range(sy0, sy1 + 1):
                    yp = py + 0.5
                    dy0 = yp - ay
                    row_off = (py - y0) * bw - x0
                    for px_x in range(sx0, sx1 + 1):
                        xp = px_x + 0.5
                        if denom == 0.0:
                            d_seg = math.hypot(xp - ax, dy0)
                        else:
                            t = ((xp - ax) * vx + dy0 * vy) * inv_denom
                            if t < 0.0:
                                t = 0.0
                            elif t > 1.0:
                                t = 1.0
                            d_seg = math.hypot(xp - (ax + t * vx), yp - (ay + t * vy))
                        cov = pad_lim - d_seg
                        if cov > best_cov[row_off + px_x]:
                            best_cov[row_off + px_x] = cov
            layer = new_hi()
            px = layer.load()
            cr, cg, cb, ca = color
            for py in range(y0, y1 + 1):
                row_off = (py - y0) * bw - x0
                for px_x in range(x0, x1 + 1):
                    cov = best_cov[row_off + px_x]
                    if cov > 0.0:
                        px[px_x, py] = (cr, cg, cb, ca if cov >= 1.0 else int(round(ca * cov)))
            hi_img.alpha_composite(layer)

        def draw_duotone_poly(
            hi_img: Image.Image,
            pts: list[tuple[float, float]],
            fill_col: tuple[int, int, int, int],
            outline_col: tuple[int, int, int, int],
            half_w: float = HALF_STROKE_64,
        ) -> None:
            """Draw a Fluent Duotone polygon with uniform outline weight matching STROKE_HI."""
            composite_poly(hi_img, pts, fill_col)
            edges = [(pts[i], pts[(i + 1) % len(pts)]) for i in range(len(pts))]
            composite_capsule_path(hi_img, edges, half_w, outline_col)

        def draw_duotone_circle(
            hi_img: Image.Image,
            cx: float,
            cy: float,
            radius: float,
            fill_col: tuple[int, int, int, int],
            outline_col: tuple[int, int, int, int],
            stroke_w: float = STROKE_64,
        ) -> None:
            """Draw a Fluent Duotone circle with uniform ring thickness."""
            composite_sdf_ring(hi_img, cx, cy, radius, fill_col)
            composite_sdf_ring(hi_img, cx, cy, radius, outline_col, r_inner=max(0.0, radius - stroke_w))

        def star_pts(cx: float, cy: float, outer_r: float, inner_r: float) -> list[tuple[float, float]]:
            pts = []
            for i in range(10):
                angle = -math.pi / 2.0 + i * math.pi / 5.0
                r = outer_r if i % 2 == 0 else inner_r
                pts.append((cx + r * math.cos(angle), cy + r * math.sin(angle)))
            return pts

        def sym_shield_fill(hi_img: Image.Image, outline_col, fill_col) -> None:
            pts = [(C, 7.5), (52.0, 14.5), (52.0, 32.5), (C, 56.5), (12.0, 32.5), (12.0, 14.5)]
            draw_duotone_poly(hi_img, pts, fill_col, outline_col)

        def draw_magnifying_glass() -> Image.Image:
            hi = new_hi()
            composite_capsule_path(hi, [((35.5, 35.5), (52.5, 52.5))], HALF_STROKE_64 * 1.25, SKY_DARK)
            draw_duotone_circle(hi, 26.0, 26.0, 16.0, SKY_TINT, SKY)
            return finish(hi)

        # Shared pixel-snapped "+" badge overlay: zero blur on the cross and never clipped at edges.
        badge_hi = new_hi()
        pw = 2 if size == 24 else max(1, size // 16)
        arm = (
            max(1, size // 8)
            if size < 16
            else (2 if size == 16 else (3 if size <= 24 else max(2, round(size * 3.0 / 16.0))))
        )
        r_blue_px = pw * 0.5 + arm + max(1.0, size * 0.04)
        r_rim_px = r_blue_px + max(0.8, size / 24.0)
        px_lo = int(math.floor(size - r_rim_px - 0.1 - pw * 0.5))
        px_hi = px_lo + pw
        bc_px = px_lo + pw * 0.5
        bc64 = bc_px * 64.0 / size
        r_blue_64 = r_blue_px * 64.0 / size
        r_rim_64 = r_rim_px * 64.0 / size
        composite_sdf_ring(badge_hi, bc64, bc64, r_rim_64, (255, 255, 255, 238))
        composite_sdf_ring(badge_hi, bc64, bc64, r_blue_64, (3, 105, 161, 255))
        bd = ImageDraw.Draw(badge_hi)
        bd.rectangle(
            [px_lo * S, (px_lo - arm) * S, px_hi * S - 1, (px_hi + arm) * S - 1],
            fill=(255, 255, 255, 255),
        )
        bd.rectangle(
            [(px_lo - arm) * S, px_lo * S, (px_hi + arm) * S - 1, px_hi * S - 1],
            fill=(255, 255, 255, 255),
        )
        plus_badge_out = finish(badge_hi)

        def add_plus_badge(base_img: Image.Image) -> Image.Image:
            return Image.alpha_composite(base_img, plus_badge_out)

        # Palette constants (Slate & Sky Light Duotone system)
        SKY = (2, 132, 199, 255)
        SKY_DARK = (3, 105, 161, 255)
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
        GOLD = (250, 204, 21, 255)
        RED_DARK = (185, 28, 28, 255)
        RED_TINT = (254, 242, 242, 255)
        PURPLE = (139, 92, 246, 255)
        PURPLE_TINT = (245, 243, 255, 255)
        PURPLE_FRONT = (237, 233, 254, 255)
        WHITE = (255, 255, 255, 255)

        # ---------------------------------------------------------------------
        # 1. Ribbon & Controls
        # ---------------------------------------------------------------------
        # tab (Duotone Ribbon tab with active top accent bar)
        im = new_hi()
        draw_duotone_poly(
            im,
            [(10.0, 14.0), (27.0, 14.0), (33.5, 22.0), (54.0, 22.0), (54.0, 52.0), (10.0, 52.0)],
            SKY_TINT,
            SKY,
        )
        ImageDraw.Draw(im).rectangle(px_box64(13, 17, 25, 20), fill=SKY)
        icons["tab"] = finish(im)

        # tab_builtin (Built-in Office tab: crisp 2x2 grid in Duotone Slate frame)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 2, 13, 13), radius=rad(6), fill=SLATE_TINT, outline=SLATE, width=STROKE_HI)
        for bx in (4, 9):
            for by in (4, 9):
                d.rectangle(box4(bx, by, bx + 2, by + 2), fill=SLATE)
        icons["tab_builtin"] = finish(im)

        # group (Ribbon group container with pixel-snapped header band)
        im = new_hi()
        d = ImageDraw.Draw(im)
        grp_box = box4(2, 2, 13, 13)
        band_bot = max(grp_box[1] + STROKE_HI + S, snap_lo(5) * S - 1)
        d.rounded_rectangle(grp_box, radius=rad(6), fill=SKY_TINT, outline=SKY, width=STROKE_HI)
        d.rectangle([grp_box[0] + STROKE_HI, grp_box[1] + STROKE_HI, grp_box[2] - STROKE_HI, band_bot], fill=SKY_SOFT)
        d.rectangle([grp_box[0], band_bot + 1, grp_box[2], band_bot + STROKE_HI], fill=SKY)
        icons["group"] = finish(im)

        # button (Duotone rounded command pill matching dropdown / editbox / togglebutton)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 3, 13, 12), radius=rad(8), fill=SKY_SOFT, outline=SKY, width=STROKE_HI)
        d.rounded_rectangle(box4(4, 6, 7, 9), radius=rad(3), fill=SKY)
        d.rectangle(box4(9, 6, 11, 6), fill=SKY_DARK)
        d.rectangle(box4(9, 9, 11, 9), fill=SKY_DARK)
        icons["button"] = finish(im)

        # dropdown (Combo control with centered bar and crisp downward chevron)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 3, 13, 12), radius=rad(8), fill=SKY_TINT, outline=SKY, width=STROKE_HI)
        d.rectangle(box4(4, 7, 7, 8), fill=SLATE_MUTED)
        composite_poly(im, [(36.0, 26.0), (48.0, 26.0), (42.0, 38.0)], SKY_DARK)
        icons["dropdown"] = finish(im)

        # editbox (Text field with pixel-snapped centered I-beam caret)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 3, 13, 12), radius=rad(8), fill=WHITE, outline=SLATE, width=STROKE_HI)
        d.rectangle(px_box64(22, 20, 25, 43), fill=SKY)
        d.rectangle(px_box64(18, 20, 29, 23), fill=SKY)
        d.rectangle(px_box64(18, 40, 29, 43), fill=SKY)
        d.rectangle(box4(8, 7, 11, 8), fill=SLATE_LIGHT)
        icons["editbox"] = finish(im)

        # menu (Dropdown list panel with crisp items and submenu chevron)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 2, 13, 13), radius=rad(6), fill=WHITE, outline=SLATE, width=STROKE_HI)
        d.rectangle(box4(4, 4, 8, 4), fill=SKY)
        d.rectangle(box4(4, 7, 8, 7), fill=SLATE)
        d.rectangle(box4(4, 10, 8, 10), fill=SLATE)
        composite_poly(im, [(39.0, 25.0), (47.0, 32.0), (39.0, 39.0)], SKY)
        icons["menu"] = finish(im)

        # checkbox (Emerald Duotone checkbox control)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(2, 2, 13, 13), radius=rad(6), fill=GREEN_TINT, outline=GREEN_DEEP, width=STROKE_HI)
        composite_capsule_path(im, [((18.5, 32.5), (27.5, 41.5)), ((27.5, 41.5), (45.0, 22.0))], 3.0, GREEN_DEEP)
        icons["checkbox"] = finish(im)

        # togglebutton (Symmetric Indigo Duotone toggle pill)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(2, 4, 13, 11), radius=rad(15), fill=INDIGO_TINT, outline=INDIGO, width=STROKE_HI)
        composite_sdf_ring(im, 42.0, C, 9.2, INDIGO)
        icons["togglebutton"] = finish(im)

        # separator (Centered symmetric vertical divider pill)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(7, 2, 8, 13), radius=rad(4), fill=SLATE_SEP)
        icons["separator"] = finish(im)

        # item (Centered Duotone Sky circle dot)
        im = new_hi()
        draw_duotone_circle(im, C, C, 13.0, SKY_SOFT, SKY)
        icons["item"] = finish(im)

        # shield (Symmetric preserved commands shield)
        im = new_hi()
        sym_shield_fill(im, SKY, SKY_SOFT)
        composite_capsule_path(im, [((C, 10.0), (C, 54.0))], HALF_STROKE_64, SKY)
        icons["shield"] = finish(im)

        # qat (Symmetric Quick Access Toolbar strip with Duotone star)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(2, 5, 13, 10), radius=rad(4), fill=AMBER_CREAM, outline=SLATE, width=STROKE_HI)
        draw_duotone_poly(im, star_pts(C, 33.5, 20.0, 8.8), GOLD, AMBER_BROWN)
        icons["qat"] = finish(im)

        # contextual (Stacked purple contextual tabs in Duotone Outline)
        im = new_hi()
        draw_duotone_poly(
            im,
            [(10.0, 22.0), (24.0, 22.0), (30.5, 28.5), (46.0, 28.5), (46.0, 54.0), (10.0, 54.0)],
            PURPLE_TINT,
            PURPLE,
        )
        draw_duotone_poly(
            im,
            [(22.0, 11.0), (35.0, 11.0), (41.5, 17.5), (54.0, 17.5), (54.0, 42.0), (22.0, 42.0)],
            PURPLE_FRONT,
            PURPLE,
        )
        icons["contextual"] = finish(im)

        # backstage (Backstage file page layout)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(2, 2, 13, 13), radius=rad(6), fill=SKY_SOFT, outline=SKY, width=STROKE_HI)
        d.rounded_rectangle(box4(4, 4, 6, 6), radius=rad(2), fill=SKY_DARK)
        d.rectangle(box4(4, 9, 11, 9), fill=SKY_DARK)
        d.rectangle(box4(4, 11, 9, 11), fill=SKY_DARK)
        icons["backstage"] = finish(im)

        # jump_xml (Crisp XML card with legible </> brackets)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(2, 2, 13, 13), radius=rad(6), fill=SKY_TINT, outline=SKY, width=STROKE_HI)
        xml_hw = max(1.5, HALF_STROKE_64)
        composite_capsule_path(im, [((25.0, 24.5), (17.5, C)), ((17.5, C), (25.0, 39.5))], xml_hw, SKY)
        composite_capsule_path(im, [((39.0, 24.5), (46.5, C)), ((46.5, C), (39.0, 39.5))], xml_hw, SKY)
        composite_capsule_path(im, [((34.5, 21.0), (29.5, 43.0))], xml_hw, SKY_DARK)
        icons["jump_xml"] = finish(im)

        # ---------------------------------------------------------------------
        # 2. Actions & Editor Tools
        # ---------------------------------------------------------------------
        # open_file (Duotone open folder with uniform outline weight)
        im = new_hi()
        draw_duotone_poly(
            im,
            [(10.0, 14.0), (24.0, 14.0), (29.5, 20.5), (48.0, 20.5), (48.0, 50.0), (10.0, 50.0)],
            SKY_BG,
            SKY,
        )
        draw_duotone_poly(
            im,
            [(15.5, 27.5), (54.0, 27.5), (48.0, 50.0), (10.0, 50.0)],
            SKY_SOFT,
            SKY,
        )
        icons["open_file"] = finish(im)

        # save (High-contrast Emerald Duotone floppy disk with pixel-snapped details)
        im = new_hi()
        d = ImageDraw.Draw(im)
        draw_duotone_poly(
            im,
            [(10.0, 10.0), (44.0, 10.0), (54.0, 20.0), (54.0, 54.0), (10.0, 54.0)],
            GREEN_TINT,
            FOREST_GREEN,
        )
        d.rectangle(px_box64(19, 12, 39, 25), fill=FOREST_GREEN)
        d.rectangle(px_box64(30, 14, 36, 23), fill=GREEN_TINT)
        d.rounded_rectangle(px_box64(17, 33, 46, 51), radius=rad(3), fill=WHITE, outline=FOREST_GREEN, width=max(S, STROKE_HI // 2))
        d.rectangle(px_box64(21, 38, 42, 41), fill=FOREST_GREEN)
        d.rectangle(px_box64(21, 44, 37, 47), fill=FOREST_GREEN)
        icons["save"] = finish(im)

        # sync (Smooth circular refresh arc + Duotone arrowhead)
        im = new_hi()
        segs = []
        start_a = math.radians(42.0)
        end_a = math.radians(312.0)
        n_segs = 32
        pts_arc = [
            (C + 19.5 * math.cos(start_a + (end_a - start_a) * i / n_segs), C + 19.5 * math.sin(start_a + (end_a - start_a) * i / n_segs))
            for i in range(n_segs + 1)
        ]
        for i in range(n_segs):
            segs.append((pts_arc[i], pts_arc[i + 1]))
        composite_capsule_path(im, segs, HALF_STROKE_64 * 1.35, SKY)
        composite_poly(im, [(39.0, 23.0), (54.0, 23.0), (52.0, 8.5)], SKY_DARK)
        icons["sync"] = finish(im)

        # validate (Symmetric emerald shield + crisp checkmark)
        im = new_hi()
        sym_shield_fill(im, GREEN_DEEP, GREEN_TINT)
        composite_capsule_path(im, [((21.0, 32.5), (29.0, 40.5)), ((29.0, 40.5), (43.5, 23.5))], 2.8, GREEN_DEEP)
        icons["validate"] = finish(im)

        # copy (Dual document sheets with matched Duotone outline weight)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(5, 4, 13, 13), radius=rad(4), fill=SKY_TINT, outline=SKY, width=STROKE_HI)
        draw_duotone_poly(
            im,
            [(10.0, 10.0), (33.5, 10.0), (42.0, 18.5), (42.0, 46.0), (10.0, 46.0)],
            WHITE,
            SLATE,
        )
        icons["copy"] = finish(im)

        # search & vba_scan (Unified Duotone magnifying glass)
        icons["search"] = draw_magnifying_glass()
        icons["vba_scan"] = icons["search"].copy()

        # rename (Crisp 45-degree Duotone pencil)
        im = new_hi()
        draw_duotone_poly(
            im,
            [(11.5, 52.5), (16.5, 38.0), (43.0, 11.5), (52.5, 21.0), (26.0, 47.5)],
            SKY_SOFT,
            SKY_DARK,
        )
        composite_poly(im, [(11.5, 52.5), (16.5, 38.0), (26.0, 47.5)], SKY)
        composite_poly(im, [(38.5, 16.0), (43.0, 11.5), (52.5, 21.0), (48.0, 25.5)], SKY)
        icons["rename"] = finish(im)

        # macro (Crisp Amber Duotone lightning bolt)
        im = new_hi()
        bolt_pts = [(37.5, 9.5), (17.5, 33.5), (30.0, 33.5), (25.5, 54.5), (46.5, 28.5), (34.0, 28.5)]
        draw_duotone_poly(im, bolt_pts, AMBER, AMBER_BROWN)
        icons["macro"] = finish(im)

        # star (Symmetric 5-pointed Duotone star)
        im = new_hi()
        draw_duotone_poly(im, star_pts(C, 34.0, 24.5, 10.5), GOLD, AMBER_BROWN)
        icons["star"] = finish(im)

        # clear (Duotone prohibited circle with diagonal slash)
        im = new_hi()
        draw_duotone_circle(im, C, C, 22.5, RED_TINT, RED_DARK)
        composite_capsule_path(im, [((18.0, 18.0), (46.0, 46.0))], HALF_STROKE_64 * 1.2, RED_DARK)
        icons["clear"] = finish(im)

        # image (Duotone picture frame with sun and mountain peaks)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(2, 2, 13, 13), radius=rad(6), fill=GREEN_TINT, outline=GREEN_DEEP, width=STROKE_HI)
        draw_duotone_circle(im, 20.5, 20.5, 4.8, AMBER, AMBER_BROWN, stroke_w=STROKE_64 * 0.55)
        composite_poly(im, [(12.0, 52.0), (26.0, 29.0), (36.5, 41.5), (43.5, 33.0), (52.0, 52.0)], GREEN_DEEP)
        icons["image"] = finish(im)

        # insert_after (Vertical Slate anchor bar + solid Sky arrow, no outline)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(2, 3, 3, 12), radius=rad(2), fill=SLATE)
        composite_poly(
            im,
            [(20.0, 26.0), (38.0, 26.0), (38.0, 16.0), (56.0, C), (38.0, 48.0), (38.0, 38.0), (20.0, 38.0)],
            SKY,
        )
        icons["insert_after"] = finish(im)

        # move_up / move_down (Solid mirror-symmetric Sky arrows, no outline)
        def make_move_arrow(up: bool) -> Image.Image:
            hi = new_hi()
            up_pts = [(C, 8.0), (54.0, 32.0), (40.0, 32.0), (40.0, 56.0), (24.0, 56.0), (24.0, 32.0), (10.0, 32.0)]
            pts = up_pts if up else [(px, 64.0 - py) for px, py in up_pts]
            composite_poly(hi, pts, SKY)
            return finish(hi)

        icons["move_up"] = make_move_arrow(True)
        icons["move_down"] = make_move_arrow(False)

        # delete (Symmetric Duotone trash bin)
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(6, 2, 9, 4), radius=rad(2), outline=RED_DARK, width=STROKE_HI)
        d.rounded_rectangle(box4(3, 5, 12, 13), radius=rad(4), fill=RED_TINT, outline=RED_DARK, width=STROKE_HI)
        d.rounded_rectangle(box4(2, 4, 13, 4), radius=rad(2), fill=RED_DARK)
        d.rectangle(box4(6, 7, 6, 11), fill=RED_DARK)
        d.rectangle(box4(9, 7, 9, 11), fill=RED_DARK)
        icons["delete"] = finish(im)

        # action_menu (Pixel-snapped symmetric 3-bar menu action icon crisp at all sizes)
        im = new_hi()
        d = ImageDraw.Draw(im)
        bar_h = max(1, (size + 2) // 13)
        bar_step = max(bar_h + 2, round(size * 3.0 / 16.0))
        bar_top = (size - (2 * bar_step + bar_h)) // 2
        mx_lo = snap_lo(3)
        mx_hi = size - mx_lo
        bar_rad = min(STROKE_HI, (bar_h * S) // 2)
        bar_col = (51, 65, 85, 255)
        for idx in range(3):
            ry = bar_top + idx * bar_step
            d.rounded_rectangle(
                [mx_lo * S, ry * S, mx_hi * S - 1, (ry + bar_h) * S - 1],
                radius=bar_rad,
                fill=bar_col,
            )
        icons["action_menu"] = finish(im)

        # expand_all / collapse_all (Symmetric Duotone rounded box with crisp + / - glyph)
        b_lo = snap_lo(2)
        b_hi = size - b_lo
        bar_w = max(2, (size // 16) * 2)
        mid = size // 2
        bar_lo = mid - bar_w // 2
        bar_hi = mid + bar_w // 2
        arm_lo = snap_lo(5)
        arm_hi = size - arm_lo
        for key, draw_plus in (("expand_all", True), ("collapse_all", False)):
            im = new_hi()
            d = ImageDraw.Draw(im)
            d.rounded_rectangle(
                [b_lo * S, b_lo * S, b_hi * S - 1, b_hi * S - 1],
                radius=rad(6.0),
                fill=SLATE_TINT,
                outline=SLATE,
                width=STROKE_HI,
            )
            d.rectangle(
                [arm_lo * S, bar_lo * S, arm_hi * S - 1, bar_hi * S - 1],
                fill=bar_col,
            )
            if draw_plus:
                d.rectangle(
                    [bar_lo * S, arm_lo * S, bar_hi * S - 1, arm_hi * S - 1],
                    fill=bar_col,
                )
            icons[key] = finish(im)

        # ---------------------------------------------------------------------
        # 3. States & Macro Status Badges
        # ---------------------------------------------------------------------
        # check_on / check_off (Symmetric 10x10 menu checkbox toggles)
        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(3, 3, 12, 12), radius=rad(6), fill=SKY_SOFT, outline=SKY, width=STROKE_HI)
        composite_capsule_path(im, [((19.5, 31.5), (27.5, 39.5)), ((27.5, 39.5), (43.5, 22.5))], 2.8, SKY_DARK)
        icons["check_on"] = finish(im)

        im = new_hi()
        ImageDraw.Draw(im).rounded_rectangle(box4(3, 3, 12, 12), radius=rad(6), fill=WHITE, outline=SLATE_LIGHT, width=STROKE_HI)
        icons["check_off"] = finish(im)

        # macro_ok (Full-size crisp emerald checkmark, no outer circle)
        im = new_hi()
        macro_hw = max(3.6, HALF_STROKE_64 * 1.9)
        composite_capsule_path(
            im,
            [((11.0, 34.0), (25.0, 48.0)), ((25.0, 48.0), (53.0, 16.0))],
            macro_hw,
            FOREST_GREEN,
        )
        icons["macro_ok"] = finish(im)

        # macro_warn (Full-size bold amber-brown exclamation '!', no outer triangle)
        im = new_hi()
        composite_capsule_path(im, [((C, 12.0), (C, 36.0))], max(3.6, HALF_STROKE_64 * 1.9), AMBER_BROWN)
        composite_sdf_ring(im, C, 50.0, max(4.2, HALF_STROKE_64 * 2.2), AMBER_BROWN)
        icons["macro_warn"] = finish(im)

        # macro_err (Full-size symmetric crimson cross, no outer circle)
        im = new_hi()
        composite_capsule_path(im, [((13.0, 13.0), (51.0, 51.0))], macro_hw, RED_DARK)
        composite_capsule_path(im, [((51.0, 13.0), (13.0, 51.0))], macro_hw, RED_DARK)
        icons["macro_err"] = finish(im)

        # macro_pending (Full-size crisp sky lightning bolt, no outer circle)
        im = new_hi()
        composite_poly(
            im,
            [(39.0, 7.0), (14.5, 35.0), (30.0, 35.0), (24.5, 57.0), (49.5, 28.0), (34.0, 28.0)],
            SKY_DARK,
        )
        icons["macro_pending"] = finish(im)

        # ---------------------------------------------------------------------
        # 4. Office Document Icons (Word / Excel / PowerPoint)
        # ---------------------------------------------------------------------
        WORD_DARK = (16, 63, 145, 255)
        WORD_BLUE = (24, 90, 189, 255)
        WORD_MID = (43, 124, 211, 255)
        WORD_LIGHT = (65, 165, 238, 255)
        WORD_TINT = (239, 246, 255, 255)

        EXCEL_DARK = (16, 92, 53, 255)
        EXCEL_GREEN = (16, 124, 65, 255)
        EXCEL_MID = (33, 163, 102, 255)
        EXCEL_LIGHT = (51, 196, 129, 255)
        EXCEL_TINT = (236, 253, 245, 255)

        PPT_RED = (196, 62, 28, 255)
        PPT_CORAL = (210, 71, 38, 255)
        PPT_ORANGE = (237, 108, 71, 255)
        PPT_PEACH = (255, 143, 107, 255)
        PPT_TINT = (255, 245, 242, 255)

        def draw_office_badge(
            hi_img: Image.Image,
            badge_fill: tuple[int, int, int, int],
            shadow_col: tuple[int, int, int, int],
        ) -> None:
            d_badge = ImageDraw.Draw(hi_img)
            d_badge.rounded_rectangle(sbox(5, 17, 37, 49), radius=rad(6), fill=shadow_col)
            d_badge.rounded_rectangle(box4(1, 4, 8, 11), radius=rad(6), fill=badge_fill)

        # office_word
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(4, 1, 14, 14), radius=rad(6), fill=WORD_TINT, outline=WORD_BLUE, width=STROKE_HI)
        d.rectangle(box4(10, 3, 13, 3), fill=WORD_LIGHT)
        d.rectangle(box4(10, 6, 13, 6), fill=WORD_MID)
        d.rectangle(box4(10, 9, 13, 9), fill=WORD_BLUE)
        d.rectangle(box4(10, 12, 12, 12), fill=WORD_DARK)
        draw_office_badge(im, WORD_BLUE, (16, 63, 145, 55))
        composite_capsule_path(
            im,
            [
                ((9.5, 22.5), (14.0, 41.0)),
                ((14.0, 41.0), (19.75, 27.0)),
                ((19.75, 27.0), (25.5, 41.0)),
                ((25.5, 41.0), (30.0, 22.5)),
            ],
            1.6,
            WHITE,
        )
        icons["office_word"] = finish(im)

        # office_excel
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(4, 1, 14, 14), radius=rad(6), fill=EXCEL_TINT, outline=EXCEL_GREEN, width=STROKE_HI)
        d.rectangle(box4(6, 3, 13, 3), fill=EXCEL_LIGHT)
        d.rectangle(box4(10, 5, 13, 6), fill=EXCEL_LIGHT)
        d.rectangle(box4(10, 8, 13, 9), fill=EXCEL_MID)
        d.rectangle(box4(10, 11, 13, 12), fill=EXCEL_DARK)
        draw_office_badge(im, EXCEL_GREEN, (16, 92, 53, 55))
        composite_capsule_path(
            im,
            [((12.0, 23.0), (27.5, 40.5)), ((27.5, 23.0), (12.0, 40.5))],
            2.3,
            WHITE,
        )
        icons["office_excel"] = finish(im)

        # office_powerpoint
        im = new_hi()
        d = ImageDraw.Draw(im)
        d.rounded_rectangle(box4(4, 1, 14, 14), radius=rad(6), fill=PPT_TINT, outline=PPT_RED, width=STROKE_HI)
        d.rectangle(box4(6, 3, 13, 3), fill=PPT_PEACH)
        d.rectangle(box4(10, 12, 13, 12), fill=PPT_CORAL)
        scx, scy, sr = 46.5 * K, 33.5 * K, 8.5 * K
        x0 = max(0, int(math.floor(scx - sr - 1.0)))
        x1 = min(CANVAS_SIZE - 1, int(math.ceil(scx + sr + 1.0)))
        y0 = max(0, int(math.floor(scy - sr - 1.0)))
        y1 = min(CANVAS_SIZE - 1, int(math.ceil(scy + sr + 1.0)))
        disc_layer = new_hi()
        dpx = disc_layer.load()
        for py in range(y0, y1 + 1):
            dy = (py + 0.5) - scy
            for px_x in range(x0, x1 + 1):
                dx = (px_x + 0.5) - scx
                dist = math.hypot(dx, dy)
                cov = min(1.0, max(0.0, sr + 0.5 - dist))
                if cov <= 0.0:
                    continue
                if dy >= 0.0:
                    cr, cg, cb, ca = PPT_CORAL
                elif dx < 0.0:
                    cr, cg, cb, ca = PPT_ORANGE
                else:
                    cr, cg, cb, ca = PPT_PEACH
                dpx[px_x, py] = (cr, cg, cb, int(round(ca * cov)))
        im.alpha_composite(disc_layer)
        draw_office_badge(im, PPT_RED, (124, 35, 16, 55))
        composite_capsule_path(
            im,
            [
                ((13.5, 21.5), (13.5, 41.5)),
                ((13.5, 21.5), (22.0, 21.5)),
                ((22.0, 21.5), (25.8, 23.8)),
                ((25.8, 23.8), (26.3, 27.5)),
                ((26.3, 27.5), (25.8, 31.2)),
                ((25.8, 31.2), (22.0, 33.5)),
                ((22.0, 33.5), (13.5, 33.5)),
            ],
            2.05,
            WHITE,
        )
        icons["office_powerpoint"] = finish(im)

        # ---------------------------------------------------------------------
        # 5. Add (+) Badge Variants
        # ---------------------------------------------------------------------
        for base in ("tab", "group", "button"):
            icons[f"add_{base}"] = add_plus_badge(icons[base])

        return icons
