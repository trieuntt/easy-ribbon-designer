"""
Live Preview window (Tools > Live Preview): draws the Ribbon described by the XML Editor
(customUI), laid out by `core.ribbon_preview` with Office's RibbonX rules. Clicking a custom
tab / group / control selects the matching node in the Visual Tree.
"""

import io
import tkinter as tk
from tkinter import font as tkfont, ttk

from PIL import Image, ImageTk

from ..config import (
    C_ACCENT,
    C_BG_CARD,
    C_BG_WINDOW,
    C_BORDER,
    C_DANGER,
    C_SUCCESS,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_WARNING,
)
from ..core.ribbon_preview import PvColumn, PvControl, PvGroup, PvRibbon, PvRow, PvTab
from .icons import UIIconVault
from .widgets import attach_tooltip

ROW_H = 22  # one normal-size control row; Office stacks 3 rows per column
BAND_H = ROW_H * 3 + 6
LARGE_LABEL_WRAP = 66
DEFAULT_SIZE_STRING = "WWWWWWWWWW"
_BG = "#ffffff"
_BUILTIN_BG = "#f8fafc"
_DISABLED_FG = "#94a3b8"
_MENU_LIKE = ("menu", "splitButton", "gallery", "dynamicMenu")

# Generic icon per control type (UIIconVault key)
_TYPE_ICON = {
    "button": "button",
    "toggleButton": "togglebutton",
    "splitButton": "button",
    "menu": "menu",
    "dynamicMenu": "menu",
    "gallery": "image",
    "checkBox": "check_off",
    "dropDown": "dropdown",
    "comboBox": "dropdown",
    "editBox": "editbox",
}
# imageMso name fragment -> closest generic vault icon (Office's own bitmaps are not available)
_MSO_HINTS = (
    ("filesave", "save"),
    ("fileopen", "open_file"),
    ("copy", "copy"),
    ("refresh", "sync"),
    ("sync", "sync"),
    ("delete", "delete"),
    ("find", "search"),
    ("filter", "search"),
    ("zoom", "search"),
    ("happyface", "star"),
    ("star", "star"),
    ("lock", "shield"),
    ("protect", "shield"),
    ("picture", "image"),
    ("chart", "image"),
    ("macro", "macro"),
    ("visualbasic", "macro"),
    ("clear", "clear"),
    ("rename", "rename"),
    ("check", "validate"),
)


def _mso_icon_key(name: str) -> str | None:
    low = name.lower()
    return next((key for frag, key in _MSO_HINTS if frag in low), None)


def _display_label(item) -> str:
    return f"{item.label_dynamic}()" if item.label_dynamic else item.label


class LivePreviewDialog(tk.Toplevel):
    """
    Live Preview in its own non-modal window: a wide, short rectangle that fits the drawn
    Ribbon. It follows the XML Editor while open; clicking a control selects it in the tree.
    """

    def __init__(self, studio):
        super().__init__(studio)
        self.title("Live Preview")
        self.configure(bg=C_BG_WINDOW)
        self.transient(studio)
        card = tk.Frame(
            self, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1, padx=12, pady=6
        )
        card.pack(fill="both", expand=True, padx=10, pady=10)
        self.pane = LivePreviewPane(
            card, ui_icons=studio.ui_icons, on_select_key=studio.select_node_by_key
        )
        self.pane.pack(fill="both", expand=True)
        self.bind("<Escape>", lambda _e: self.destroy())

    def fit(self) -> None:
        """Size the window to the drawn Ribbon (scrolls sideways beyond 85% of the screen)."""
        self.update_idletasks()
        scale = self.winfo_fpixels("1i") / 96
        band_w = self.pane.preview_band.winfo_reqwidth()
        width = max(int(720 * scale), min(band_w, int(self.winfo_screenwidth() * 0.85)))
        self.pane.preview_canvas.configure(width=width)
        self.update_idletasks()
        master = self.master
        w, h = self.winfo_reqwidth(), self.winfo_reqheight()
        x = master.winfo_rootx() + max(0, (master.winfo_width() - w) // 2)
        y = master.winfo_rooty() + max(0, (master.winfo_height() - h) // 2)
        self.geometry(f"+{x}+{y}")  # position only: the window keeps its natural size


class LivePreviewPane(tk.Frame):
    """Simulated Office Ribbon built from the XML Editor content."""

    def __init__(self, master, ui_icons: dict, on_select_key):
        super().__init__(master, bg=C_BG_CARD)
        self.ui_icons = ui_icons
        self.on_select_key = on_select_key
        self._shown: PvRibbon | None = None
        self._custom_images: dict[str, bytes] = {}
        self._host_label = "Excel"
        self._active_tab_key: str = ""
        self._photo_cache: dict[tuple, ImageTk.PhotoImage] = {}
        self._font = tkfont.Font(family="Segoe UI", size=9)
        self._build()

    # ------------------------------------------------------------------ frame
    def _build(self) -> None:
        info_bar = tk.Frame(self, bg=C_BG_CARD, pady=4)
        info_bar.pack(fill="x")
        tk.Label(
            info_bar,
            text="Ribbon drawn from the XML Editor (customUI) with Office layout rules:",
            font=("Segoe UI", 9),
            bg=C_BG_CARD,
            fg=C_TEXT_MUTED,
        ).pack(side="left")
        self.lbl_summary = tk.Label(
            info_bar, text="", font=("Segoe UI", 9), bg=C_BG_CARD, fg=C_TEXT_MUTED
        )
        self.lbl_summary.pack(side="right")

        self.banner = tk.Label(
            self,
            text="",
            font=("Segoe UI", 9),
            bg="#fee2e2",
            fg=C_DANGER,
            anchor="w",
            justify="left",
            padx=8,
            pady=4,
        )

        self.preview_card = tk.Frame(
            self, bg="#f1f5f9", highlightbackground=C_BORDER, highlightthickness=1, padx=8, pady=8
        )
        self.preview_card.pack(fill="both", expand=True)

        self.qat_bar = tk.Frame(self.preview_card, bg="#f1f5f9")
        self.preview_tab_strip = tk.Frame(self.preview_card, bg="#e2e8f0", height=28)
        self.preview_tab_strip.pack(fill="x")

        band_outer = tk.Frame(
            self.preview_card, bg=_BG, highlightbackground="#cbd5e1", highlightthickness=1
        )
        band_outer.pack(fill="x", pady=(2, 0))
        self.preview_canvas = tk.Canvas(
            band_outer, bg=_BG, bd=0, highlightthickness=0, height=BAND_H + 40
        )
        sb_x = ttk.Scrollbar(
            band_outer,
            orient="horizontal",
            command=self.preview_canvas.xview,
            style="Horizontal.TScrollbar",
        )
        self.preview_canvas.configure(xscrollcommand=sb_x.set)
        self.preview_canvas.pack(side="top", fill="x")
        sb_x.pack(side="bottom", fill="x")

        self.preview_band = tk.Frame(self.preview_canvas, bg=_BG, padx=6, pady=4)
        self.preview_canvas.create_window((0, 0), window=self.preview_band, anchor="nw")
        self.preview_band.bind("<Configure>", self._sync_scroll)

        self.badges = tk.Frame(self.preview_card, bg="#f1f5f9")
        self.badges.pack(fill="x", pady=(6, 0))

    def _sync_scroll(self, _event=None) -> None:
        self.preview_canvas.configure(scrollregion=self.preview_canvas.bbox("all"))
        self.preview_canvas.configure(height=max(BAND_H + 40, self.preview_band.winfo_reqheight()))

    # ------------------------------------------------------------------ public
    def update_preview(
        self, ribbon: PvRibbon, custom_images: dict[str, bytes], host_label: str = "Excel"
    ) -> None:
        """Draw `ribbon`; on XML errors keep the last valid drawing under a red banner."""
        self._custom_images = custom_images
        self._host_label = host_label
        if ribbon.errors:
            kept = " - showing the last valid XML." if self._shown is not None else ""
            self.banner.config(text=f"{ribbon.errors[0]}{kept}")
            self.banner.pack(fill="x", pady=(0, 4), before=self.preview_card)
            if self._shown is None:
                self._render(PvRibbon())
            return
        self.banner.pack_forget()
        self._shown = ribbon
        self._render(ribbon)

    # ------------------------------------------------------------------ render
    def _clear(self) -> None:
        for holder in (self.qat_bar, self.preview_tab_strip, self.preview_band, self.badges):
            for widget in holder.winfo_children():
                widget.destroy()

    def _render(self, ribbon: PvRibbon) -> None:
        self._clear()
        self._render_qat(ribbon)
        tabs = ribbon.tabs
        custom_tabs = [t for t in tabs if not t.builtin]
        custom_groups = [g for t in tabs for g in t.groups if not g.builtin]
        n_ctrls = sum(
            len(row.items) for g in custom_groups for col in g.columns for row in col.rows
        )
        self.lbl_summary.config(
            text=f"{self._host_label} · {len(custom_tabs)} custom tab(s) · "
            f"{len(custom_groups)} custom group(s) · {n_ctrls} control(s)"
        )

        active = next((t for t in tabs if t.key == self._active_tab_key), None)
        if active is None:
            active = custom_tabs[0] if custom_tabs else (tabs[0] if tabs else None)
        self._active_tab_key = active.key if active else ""

        self._render_tab_strip(ribbon, active)
        if active is None:
            self._message(
                "No visible tab: the XML Editor is empty, has no <tab>, or startFromScratch hides "
                "every built-in tab. New Tab (right-click the file row) starts a design."
            )
        elif not active.groups:
            self._message("This tab has no visible group.")
        else:
            for group in active.groups:
                self._render_group(group)
        self._render_badges(ribbon)
        self.preview_band.update_idletasks()
        self._sync_scroll()

    def _message(self, text: str) -> None:
        tk.Label(
            self.preview_band, text=text, font=("Segoe UI", 9), bg=_BG, fg=C_TEXT_MUTED
        ).pack(pady=24, padx=8)

    def _render_qat(self, ribbon: PvRibbon) -> None:
        if not ribbon.qat:
            self.qat_bar.pack_forget()
            return
        self.qat_bar.pack(fill="x", pady=(0, 4), before=self.preview_tab_strip)
        tk.Label(
            self.qat_bar, text="Quick Access:", font=("Segoe UI", 8), bg="#f1f5f9", fg=C_TEXT_MUTED
        ).pack(side="left", padx=(0, 4))
        for ctrl in ribbon.qat:
            photo = self._icon(ctrl, 16) or self.ui_icons["button"]
            lbl = tk.Label(self.qat_bar, image=photo, bg="#f1f5f9", padx=2)
            lbl.pack(side="left")
            self._interactive([lbl], ctrl.tag, ctrl.key, ctrl.builtin, self._control_tip(ctrl))

    def _render_tab_strip(self, ribbon: PvRibbon, active: PvTab | None) -> None:
        file_lbl = tk.Label(
            self.preview_tab_strip,
            text="  File  ",
            font=("Segoe UI", 9),
            bg=C_SUCCESS,
            fg="#ffffff",
            padx=6,
            pady=3,
        )
        file_lbl.pack(side="left")
        attach_tooltip(
            file_lbl,
            "File (Backstage view)\n"
            + ("<backstage> customized in this XML" if ribbon.has_backstage else "Not customized"),
        )
        for tab in ribbon.tabs:
            is_active = tab is active
            if tab.contextual_set:
                fg = C_WARNING
            elif tab.builtin:
                fg = C_TEXT_MUTED
            else:
                fg = C_ACCENT if is_active else C_TEXT_PRIMARY
            text = _display_label(tab) or tab.key
            lbl = tk.Label(
                self.preview_tab_strip,
                text=f"  {text}  ",
                font=("Segoe UI", 9, "bold" if is_active else "normal"),
                bg=_BG if is_active else "#e2e8f0",
                fg=fg,
                padx=6,
                pady=3,
                cursor="hand2",
            )
            lbl.pack(side="left", padx=(2, 0))
            lbl.bind("<Button-1>", lambda _e, t=tab: self._on_tab_click(t))
            if tab.contextual_set:
                tip = f"Contextual tab '{text}'\nTab set: {tab.contextual_set} (shown in its context)"
            elif tab.builtin:
                tip = f"Built-in tab {tab.key}"
            else:
                tip = f"Custom tab '{text}'\nid: {tab.key}"
            attach_tooltip(lbl, tip)

    def _on_tab_click(self, tab: PvTab) -> None:
        self._active_tab_key = tab.key
        if not tab.builtin:
            self.on_select_key("tab", tab.key)
        if self._shown is not None:
            self._render(self._shown)

    def _render_group(self, group: PvGroup) -> None:
        bg = _BUILTIN_BG if group.builtin else _BG
        box = tk.Frame(
            self.preview_band, bg=bg, highlightbackground="#e2e8f0", highlightthickness=1, padx=4
        )
        box.pack(side="left", fill="y", padx=(0, 4))
        content = tk.Frame(box, bg=bg)
        content.pack(side="top", fill="both", expand=True)
        tk.Frame(content, bg=bg, width=1, height=BAND_H).pack(side="left")  # fixed band height

        label_row = tk.Frame(box, bg=bg)
        label_row.pack(side="bottom", fill="x")
        title = _display_label(group) or ("" if group.builtin else group.key)
        lbl = tk.Label(
            label_row,
            text=title,
            font=("Segoe UI", 8, "italic" if group.label_dynamic else "normal"),
            bg=bg,
            fg=C_TEXT_MUTED,
        )
        lbl.pack(side="left", expand=True)
        widgets = [box, content, lbl, label_row]

        if group.builtin:
            note = tk.Label(
                content, text="built-in", font=("Segoe UI", 8, "italic"), bg=bg, fg=_DISABLED_FG
            )
            note.pack(side="left", padx=10)
            attach_tooltip(lbl, f"Built-in group {group.key}\nOffice draws its own controls here.")
            return

        if group.launcher is not None:
            launcher = tk.Label(label_row, text="↘", font=("Segoe UI", 8), bg=bg, fg=C_TEXT_MUTED)
            launcher.pack(side="right")
            self._interactive(
                [launcher],
                "dialogBoxLauncher",
                group.launcher.key or group.key,
                False,
                self._control_tip(group.launcher),
            )
        for column in group.columns:
            self._render_column(content, column)
        self._interactive(widgets, "group", group.key, False, f"Group '{title}'\nid: {group.key}")

    def _render_column(self, parent, column: PvColumn) -> None:
        if column.kind == "separator":
            sep = tk.Frame(parent, bg="#cbd5e1", width=1)
            sep.pack(side="left", fill="y", padx=4, pady=2)
            if column.key:
                self._interactive([sep], "separator", column.key, False, "separator")
            return
        col = tk.Frame(parent, bg=_BG)
        col.pack(side="left", fill="y", padx=2, anchor="n")
        if column.kind == "large":
            self._render_large(col, column.rows[0].items[0])
            return
        for row in column.rows:
            row_frame = tk.Frame(col, bg=_BG, height=ROW_H)
            row_frame.pack(side="top", anchor="w", fill="x")
            self._render_row(row_frame, row)

    def _render_row(self, parent, row: PvRow) -> None:
        if row.kind == "buttonGroup":
            joined = tk.Frame(parent, bg=_BG, highlightbackground="#cbd5e1", highlightthickness=1)
            joined.pack(side="left", pady=1)
            for item in row.items:
                self._render_normal(joined, item, pad=0)
            return
        for item in row.items:
            self._render_normal(parent, item)

    # ------------------------------------------------------------------ controls
    def _render_large(self, parent, ctrl: PvControl) -> None:
        fg = C_TEXT_PRIMARY if ctrl.enabled else _DISABLED_FG
        widgets = [parent]
        if ctrl.show_image:
            photo = self._icon(ctrl, 32) or self._type_icon(ctrl, 32)
            if photo is not None:
                img = tk.Label(parent, image=photo, bg=_BG)
                img.pack(side="top", pady=(2, 1))
                widgets.append(img)
        text = _display_label(ctrl)
        if ctrl.tag in _MENU_LIKE:
            text = f"{text} ▾" if text else "▾"
        if ctrl.show_label and text:
            lbl = tk.Label(
                parent,
                text=text,
                font=("Segoe UI", 9, "italic" if ctrl.label_dynamic else "normal"),
                bg=_BG,
                fg=fg,
                wraplength=LARGE_LABEL_WRAP,
                justify="center",
            )
            lbl.pack(side="top")
            widgets.append(lbl)
        self._interactive(widgets, ctrl.tag, ctrl.key, ctrl.builtin, self._control_tip(ctrl))

    def _render_normal(self, parent, ctrl: PvControl, pad: int = 2) -> None:
        fg = C_TEXT_PRIMARY if ctrl.enabled else _DISABLED_FG
        frame = tk.Frame(parent, bg=_BG)
        frame.pack(side="left", padx=pad, pady=1)
        widgets = [frame]
        font = ("Segoe UI", 9, "italic" if ctrl.label_dynamic else "normal")
        text = _display_label(ctrl)

        photo = None
        if ctrl.tag == "checkBox":
            photo = self.ui_icons["check_off"]
        elif ctrl.show_image:
            photo = self._icon(ctrl, 16)
        if photo is not None:
            img = tk.Label(frame, image=photo, bg=_BG)
            img.pack(side="left")
            widgets.append(img)

        if ctrl.tag in ("dropDown", "comboBox", "editBox"):
            if ctrl.show_label and text:
                lbl = tk.Label(frame, text=text, font=font, bg=_BG, fg=fg)
                lbl.pack(side="left", padx=(2, 4))
                widgets.append(lbl)
            width = self._font.measure(ctrl.attrs.get("sizeString") or DEFAULT_SIZE_STRING)
            field_box = tk.Frame(
                frame, bg=_BG if ctrl.tag != "editBox" else "#f8fafc",
                highlightbackground=C_BORDER, highlightthickness=1, width=width + 18, height=18,
            )
            field_box.pack(side="left")
            field_box.pack_propagate(False)
            shown = ""
            if ctrl.tag == "dropDown" and ctrl.children:
                shown = _display_label(ctrl.children[0])
            tk.Label(field_box, text=shown, font=("Segoe UI", 9), bg=field_box.cget("bg"), fg=fg,
                     anchor="w").pack(side="left", fill="x", expand=True, padx=2)
            if ctrl.tag != "editBox":
                tk.Label(field_box, text="▾", font=("Segoe UI", 8), bg=field_box.cget("bg"),
                         fg=C_TEXT_MUTED).pack(side="right")
            widgets.append(field_box)
        else:
            if ctrl.tag in _MENU_LIKE:
                text = f"{text} ▾" if text else "▾"
            if (ctrl.show_label or photo is None) and text:
                lbl = tk.Label(frame, text=text, font=font, bg=_BG, fg=fg)
                lbl.pack(side="left", padx=(2, 0))
                widgets.append(lbl)
        self._interactive(widgets, ctrl.tag, ctrl.key, ctrl.builtin, self._control_tip(ctrl))

    def _render_badges(self, ribbon: PvRibbon) -> None:
        chips: list[tuple[str, str]] = []
        if ribbon.start_from_scratch:
            chips.append(("startFromScratch: built-in tabs hidden", C_WARNING))
        for id_mso, action in ribbon.commands:
            chips.append((f"<command idMso=\"{id_mso}\"> → {action or 'repurposed'}", C_ACCENT))
        if ribbon.has_backstage:
            chips.append(("<backstage> customized (File tab)", C_ACCENT))
        for note in ribbon.notes:
            chips.append((note, C_WARNING))
        for text, color in chips:
            tk.Label(
                self.badges, text=text, font=("Segoe UI", 8), bg="#ffffff", fg=color,
                highlightbackground="#cbd5e1", highlightthickness=1, padx=6, pady=1,
            ).pack(side="left", padx=(0, 4))

    # ------------------------------------------------------------------ helpers
    def _interactive(self, widgets, tag: str, key: str, builtin: bool, tip: str) -> None:
        for w in widgets:
            attach_tooltip(w, tip)
            if key:
                w.configure(cursor="hand2")
                w.bind("<Button-1>", lambda _e, t=tag, k=key: self.on_select_key(t, k), add="+")

    @staticmethod
    def _control_tip(ctrl: PvControl) -> str:
        lines = [f"<{ctrl.tag}> {_display_label(ctrl) or ''}".rstrip()]
        if ctrl.key:
            lines.append(f"{'idMso' if ctrl.builtin else 'id'}: {ctrl.key}")
        for attr in ("onAction", "onChange", "getPressed", "screentip", "supertip", "keytip"):
            if ctrl.attrs.get(attr):
                lines.append(f"{attr}: {ctrl.attrs[attr]}")
        if ctrl.image:
            kind, name = ctrl.image
            lines.append(
                {"custom": f"image: {name} (custom PNG)", "mso": f"imageMso: {name} (generic icon)",
                 "dynamic": f"getImage: {name}"}[kind]
            )
        if not ctrl.enabled:
            lines.append("enabled: false")
        return "\n".join(lines)

    def _type_icon(self, ctrl: PvControl, size: int):
        key = _TYPE_ICON.get(ctrl.tag)
        return self._vault_photo(key, size, ctrl.enabled) if key else None

    def _icon(self, ctrl: PvControl, size: int):
        """Icon for a control at `size` px, or None when Office would draw none."""
        if ctrl.image is None:
            return None
        kind, name = ctrl.image
        if kind == "custom":
            photo = self._custom_photo(name, size, ctrl.enabled)
            return photo if photo is not None else self._type_icon(ctrl, size)
        if kind == "mso":
            key = _mso_icon_key(name)
            if key:
                return self._vault_photo(key, size, ctrl.enabled)
        return self._type_icon(ctrl, size) or self._vault_photo("button", size, ctrl.enabled)

    def _vault_photo(self, key: str, size: int, enabled: bool = True):
        cache_key = ("vault", key, size, enabled)
        if cache_key not in self._photo_cache:
            img = UIIconVault.get_images(size).get(key)
            if img is None:
                return None
            self._photo_cache[cache_key] = ImageTk.PhotoImage(_faded(img) if not enabled else img)
        return self._photo_cache[cache_key]

    def _custom_photo(self, icon_id: str, size: int, enabled: bool):
        data = self._custom_images.get(icon_id)
        if not data:
            return None
        cache_key = ("custom", icon_id, size, enabled, hash(data))
        if cache_key not in self._photo_cache:
            try:
                img = Image.open(io.BytesIO(data)).convert("RGBA")
            except Exception:
                return None
            img = img.resize((size, size), Image.Resampling.LANCZOS)
            self._photo_cache[cache_key] = ImageTk.PhotoImage(_faded(img) if not enabled else img)
        return self._photo_cache[cache_key]


def _faded(img: Image.Image) -> Image.Image:
    """Disabled look: same icon at 40% opacity."""
    faded = img.copy()
    faded.putalpha(faded.getchannel("A").point(lambda a: int(a * 0.4)))
    return faded
