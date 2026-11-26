"""
Main studio window coordinator (`RibbonDesignerStudio`) connecting the Treeview explorer,
dual-engine XML/VBA panes, Live Preview, and OpenXML / schema core services.
"""

import os
import shutil
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import types
import xml.etree.ElementTree as ET
from PIL import Image, ImageTk

from ..config import (
    C_ACCENT,
    C_ACCENT_HOVER,
    C_BG_CARD,
    C_BG_WINDOW,
    C_BORDER,
    C_BORDER_FOCUS,
    C_BORDER_HOVER,
    C_BTN_DISABLED_FG,
    C_CHIP_BG,
    C_CHIP_HOVER,
    C_DANGER,
    C_SEL_BG,
    C_SEL_FG,
    C_SURFACE_MUTED,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_TEXT_SECONDARY,
    C_TREE_BG,
    C_TREE_FG,
    C_TREE_HOVER_BG,
    C_TREE_SEL_BG,
    C_TREE_SEL_FG,
    C_XML_ATTR,
    C_XML_STRING,
    FONT_UI_BODY,
    FONT_UI_BODY_BOLD,
    FONT_UI_BODY_ITALIC,
    FONT_UI_TREE,
    FONT_UI_TREE_ITALIC,
    __app_name__,
    __version__,
    add_recent_file,
    clear_recent_files,
    get_recent_files,
    remove_recent_file,
    resource_path,
)
from ..constants import (
    CUSTOM_UI_07_PATH,
    CUSTOM_UI_14_PATH,
    OFFICE_2007_NS,
    OFFICE_2010_NS,
    RE_MACRO_VALID,
    STARTER_TEMPLATES,
)
from ..core import (
    UnsupportedOfficeFormatError,
    VbaProjectSnapshot,
    VbaProtectedError,
    VbaTrustAccessError,
    WorkCopy,
    analyze_callback_links,
    atomic_copy_file,
    build_ribbon_preview,
    builtin_tab_choices,
    check_file_open_by_other_app,
    clean_office_package,
    create_session_backup,
    create_work_copy,
    default_output_path,
    detect_office_host,
    extract_ribbon_callbacks,
    find_leftover_work_copy,
    find_validation_error_lines,
    format_xml_string,
    generate_dynamic_callback_stub,
    inject_office_package,
    launch_document_in_office,
    list_session_backups,
    model_to_xml,
    read_office_package,
    read_vba_project_com,
    validate_ribbon_xml,
    verify_office_package,
    xml_to_model,
)
from ..core.vba_com import office_doc_has_unsaved_changes
from ..models import (
    ID_PREFIXES,
    RibbonNode,
    id_core_from_label,
    macro_attr_key,
    node_title,
    safe_xml_id,
)
from .code_panes import XmlEditorPane
from .context_menu import show_document_context_menu, show_tree_context_menu
from .dialogs import (
    CustomIconManagerDialog,
    DropdownItemsDialog,
    IconPickerDialog,
    NewNodeAnswer,
    group_position_choices,
    prompt_label_id_dialog,
    prompt_text_dialog,
    run_vba_scan_async,
    show_vba_scan_error,
    show_vba_stub_dialog,
    tab_position_choices,
)
from .icons import UIIconVault
from .preview_pane import LivePreviewDialog
from .properties_inspector import PropertiesInspector
from .widgets import (
    FlatMenuBar,
    FlatPopupMenu,
    SmartHoverTooltip,
    StudioButton,
    attach_tooltip,
    button_icon_size,
    create_studio_button,
)

_PRESERVED_LABEL_MAP = (
    ("Commands", "commands"),
    ("Quick Access", "qat"),
    ("QAT", "qat"),
    ("Contextual", "contextualTabs"),
    ("Backstage", "backstage"),
)


def _preserved_block_from_label(txt: str) -> str | None:
    for keyword, block_key in _PRESERVED_LABEL_MAP:
        if keyword in txt:
            return block_key
    return None


_ACTIONS_TOOLTIP = "Menu Action"
_GUTTER_TOGGLE_W = 24  # only column in left gutter: straight +/- expand/collapse column
_GUTTER_WIDTH = _GUTTER_TOGGLE_W
_TREE_TIP_DELAY_MS = 500  # pointer must rest on a row this long before its tooltip appears
_TREE_TIP_FOLLOW_MS = 150  # moving on from a visible tooltip: the next one follows quickly
_TREE_TIP_WARM_S = 0.5  # how long after a tooltip closes the quick-follow still applies
_TREE_TIP_GUARD_TAG = "RibbonTreeTooltipGuard"
_TREE_HOVER_BTN_BG = C_CHIP_HOVER  # hover background of the +/- toggle box and action button
_TREE_ROW_HEIGHT = 31  # px per Explorer row (1-line clean row)
_SCROLLBAR_SIZE = 14  # px thickness of every vertical / horizontal scrollbar (was 11)
_SPLIT_DEFAULT_RATIO = 0.25  # Explorer share of the workspace width (25% Tree Explorer, 75% XML Editor)
_SPLIT_LEFT_MIN = 280  # px: deep tree rows stay readable at 25/75 split
_SPLIT_RIGHT_MIN = 420  # px: XML editor stays usable without horizontal scroll
_SPLIT_SASH_WIDTH = 8  # px: draggable gap between the two panes (same as the old gap)
_LEFT_SPLIT_DEFAULT_RATIO = 0.48  # Top half Tree Explorer, bottom half Properties Inspector
_LEFT_SPLIT_TOP_MIN = 140
_LEFT_SPLIT_BOTTOM_MIN = 170
_LEFT_SPLIT_SASH_WIDTH = 6


# Muted row under an empty Tab / Group (Office does not show them until they have content)
_EMPTY_HINTS = {
    "tab": "Empty - right-click → Add Group inside Tab",
    "group": "Empty - right-click → Insert Control",
}


def _id_prefix(node: RibbonNode) -> str:
    """ID-safe fragment of `node_id` for generated child IDs (idQ values contain ':')."""
    return safe_xml_id(node.node_id, prefix="id")


class TreeGutter(tk.Canvas):
    """
    Synchronized left gutter for the Ribbon Explorer tree providing the single straight
    vertical `+` / `-` expand/collapse column aligned on the far left of every branch row.
    """

    def __init__(self, master: tk.Widget, *, studio: "RibbonDesignerStudio", tree: ttk.Treeview):
        super().__init__(
            master,
            width=_GUTTER_WIDTH,
            bg=C_TREE_BG,
            bd=0,
            highlightthickness=0,
            cursor="arrow",
        )
        self.studio = studio
        self.tree = tree
        self._redraw_job: str | None = None
        self._hover_item: str = ""

        self.bind("<Motion>", self._on_motion)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)
        self.bind("<Double-Button-1>", self._on_double_click)
        self.bind("<Button-3>", self._on_right_click)
        self.bind("<MouseWheel>", self._on_mousewheel)
        self.bind("<Configure>", lambda _e: self.schedule_redraw())
        self.bind("<Destroy>", self._on_destroy)

    def _on_destroy(self, _event=None) -> None:
        if self._redraw_job is not None:
            try:
                self.after_cancel(self._redraw_job)
            except tk.TclError:
                pass
            self._redraw_job = None

    def clear_hover(self) -> None:
        if self._hover_item:
            self._hover_item = ""
            self.configure(cursor="arrow")
            self.schedule_redraw()

    def hit_toggle(self, x: int, y: int) -> str:
        if not (0 <= x < _GUTTER_WIDTH):
            return ""
        item_id = self.tree.identify_row(y)
        if not item_id or not self.tree.exists(item_id) or not self.tree.get_children(item_id):
            return ""
        return item_id

    def toggle_bbox(self, item_id: str) -> tuple[int, int, int, int] | tuple[()]:
        if not item_id or not self.tree.exists(item_id) or not self.tree.get_children(item_id):
            return ()
        bbox = self.tree.bbox(item_id)
        if not bbox:
            return ()
        return (0, bbox[1], _GUTTER_TOGGLE_W, bbox[3])

    def schedule_redraw(self) -> None:
        if self._redraw_job is not None:
            return
        try:
            self._redraw_job = self.after_idle(self.redraw)
        except tk.TclError:
            self._redraw_job = None

    def redraw(self) -> None:
        self._redraw_job = None
        try:
            if not self.winfo_exists() or not self.tree.winfo_exists():
                return
        except tk.TclError:
            return

        self.delete("all")
        canvas_h = max(self.winfo_height(), 1)
        w = _GUTTER_WIDTH
        sel = set(self.tree.selection())
        hovered_row = self.studio._hovered_tree_item

        def walk(parent: str) -> None:
            for iid in self.tree.get_children(parent):
                bbox = self.tree.bbox(iid)
                if bbox:
                    _rx, ry, _rw, rh = bbox
                    if iid in sel:
                        row_bg = C_TREE_SEL_BG
                    elif iid == hovered_row:
                        row_bg = C_TREE_HOVER_BG
                    else:
                        row_bg = C_TREE_BG

                    self.create_rectangle(0, ry, w - 1, ry + rh, fill=row_bg, outline="")

                    if self.tree.get_children(iid):
                        tx = _GUTTER_TOGGLE_W // 2
                        cy = ry + rh // 2
                        is_tog_hover = self._hover_item == iid
                        is_open = bool(self.tree.item(iid, "open"))
                        if is_tog_hover:
                            self.create_rectangle(
                                tx - 9,
                                cy - 9,
                                tx + 9,
                                cy + 9,
                                fill=_TREE_HOVER_BTN_BG,
                                outline="",
                            )
                        box_fill = C_SURFACE_MUTED if is_tog_hover else C_BG_CARD
                        box_outline = C_ACCENT if is_tog_hover else C_BORDER_HOVER
                        sign_fg = C_ACCENT if is_tog_hover else C_TEXT_SECONDARY
                        self.create_rectangle(
                            tx - 5,
                            cy - 5,
                            tx + 5,
                            cy + 5,
                            fill=box_fill,
                            outline=box_outline,
                        )
                        # Symmetric 7px bars drawn as rectangles so pixel geometry is exact across DPI
                        self.create_rectangle(tx - 3, cy, tx + 4, cy + 1, fill=sign_fg, outline="")
                        if not is_open:
                            self.create_rectangle(
                                tx, cy - 3, tx + 1, cy + 4, fill=sign_fg, outline=""
                            )

                if self.tree.item(iid, "open"):
                    walk(iid)

        walk("")
        self.create_line(w - 1, 0, w - 1, canvas_h, fill=C_CHIP_BG)

    def _on_motion(self, event) -> None:
        item_id = self.tree.identify_row(event.y)
        hover_item = self.hit_toggle(event.x, event.y)
        hover_changed = hover_item != self._hover_item
        self._hover_item = hover_item
        self.configure(cursor="hand2" if hover_item else "arrow")
        self.studio._set_hovered_dots_item("")
        row_changed = self.studio._apply_row_hover(item_id, redraw_gutter=False)
        if hover_changed or row_changed:
            self.redraw()
        if item_id != self.studio._tip_suppressed_row:
            self.studio._tip_suppressed_row = ""
        self.studio._update_row_tooltip_for(item_id, over_actions=False)

    def _on_leave(self, _event=None) -> None:
        self.clear_hover()
        self.studio._on_tree_leave()

    def _on_click(self, event) -> str:
        if hasattr(self.studio, "menubar"):
            self.studio.menubar.close_all()
        self.studio._suppress_tree_tooltip(event)
        item_id = self.tree.identify_row(event.y)
        if not item_id or item_id == self.studio._hint_item:
            return "break"
        toggle_iid = self.hit_toggle(event.x, event.y)
        if toggle_iid:
            self.tree.item(toggle_iid, open=not bool(self.tree.item(toggle_iid, "open")))
            self.redraw()
            return "break"
        if self.tree.exists(item_id):
            self.tree.selection_set(item_id)
            self.tree.focus(item_id)
            self.tree.focus_set()
            self.studio._on_tree_select()
        return "break"

    def _on_double_click(self, event) -> str:
        if self.hit_toggle(event.x, event.y):
            return self._on_click(event)
        return "break"

    def _on_right_click(self, event) -> str:
        if hasattr(self.studio, "menubar"):
            self.studio.menubar.close_all()
        self.studio._on_tree_right_click(event)
        return "break"

    def _on_mousewheel(self, event) -> str:
        self.studio._suppress_tree_tooltip()
        self.tree.yview_scroll(int(-1 * (event.delta / 120)), "units")
        self.schedule_redraw()
        return "break"


class RibbonDesignerStudio(tk.Tk):
    """Main Tkinter IDE window coordinating Ribbon visual tree, XML, VBA, and Office I/O."""

    _MESSAGE_COLORS = {
        "idle": C_TEXT_SECONDARY,
        "active": C_ACCENT,
        "success": C_XML_STRING,
        "warning": C_XML_ATTR,
        "error": C_DANGER,
    }

    def __init__(self, initial_file: str | None = None):
        super().__init__()
        self.withdraw()
        self.title(f"{__app_name__} v{__version__}")
        self.configure(bg=C_BG_WINDOW)

        # Document layer: hidden working copy of the opened original (VBA COM runs on it).
        # Ribbon layer: model / XML editor / custom_icons in memory. Save = both -> output_path
        # (`<stem>_CustomUI<ext>`, fixed at open).
        self.work_copy: WorkCopy | None = None
        self.output_path: str = ""
        self._output_confirmed: bool = False
        self._last_saved_at: str = ""
        self._xml_namespace: str = OFFICE_2010_NS
        self._xml_part_label: str = "customUI14.xml"
        self._xml_version_var = tk.StringVar(value=OFFICE_2010_NS)
        self._tree_undo_stack: list[tuple[str, str, str]] = []
        self._tree_redo_stack: list[tuple[str, str, str]] = []
        self._clipboard_node: RibbonNode | None = None
        self._drag_source_item: str | None = None
        self._file_row_id: str = ""
        self._doc_row_id: str = ""
        self._hint_item: str = ""
        self._pointer_row: str = ""
        self._hovered_dots_item: str = ""
        self._item_icon_key: dict[str, str] = {}
        self._action_rows: set[str] = set()
        # Tree tooltip state (see _update_tree_tooltip)
        self._tip_key: tuple[str, str] | None = None
        self._tip_suppressed_row: str = ""
        self._tip_last_visible_at: float = 0.0
        self._vba_dirty: bool = False
        self._saved_state: tuple[str, tuple] = ("", ())
        self.vba_snapshot: VbaProjectSnapshot | None = None
        self._detected_host: str | None = None
        self._detected_macro_enabled: bool | None = None
        self._vba_scanning: bool = False
        self._vba_scan_error: str | None = None
        self._macro_manager = None
        self._preview_dialog: LivePreviewDialog | None = None
        self.ribbon_model: RibbonNode = RibbonNode("root", "customUI")
        self.selected_node: RibbonNode | None = None
        self._syncing_code: bool = False
        self._synced_xml_text: str = ""
        self._xml_check_after_id: str | None = None
        self._xml_alert_active: bool = False
        self._message_text: str = "Ready"
        self._message_detail: str = ""
        self._hovered_tree_item: str | None = None
        self._node_map: dict[str, RibbonNode] = {}
        self._item_map: dict[RibbonNode, str] = {}

        # Embedded Custom PNG Icons Manager: {icon_id: bytes}
        self.custom_icons: dict[str, bytes] = {}

        # Native 16x16 Vector UI Icon Vault (menus); the Explorer tree uses the DPI-scaled set,
        # capped so an icon never makes a row taller than _TREE_ROW_HEIGHT.
        self.ui_icons: dict[str, ImageTk.PhotoImage] = UIIconVault.get_photos()
        self.ui_disabled_icons: dict[str, ImageTk.PhotoImage] = UIIconVault.get_disabled_photos()
        self._tree_icon_size = min(button_icon_size(self), _TREE_ROW_HEIGHT - 4)
        self.tree_icons: dict[str, ImageTk.PhotoImage] = UIIconVault.get_photos(
            self._tree_icon_size
        )
        self._build_tree_action_icons()

        self._init_theme()
        self._build_ui()

        self.update_idletasks()
        scr_w = self.winfo_screenwidth()
        scr_h = self.winfo_screenheight()
        w = min(1280, int(scr_w * 0.90))
        h = min(760, int(scr_h * 0.88))
        x = (scr_w - w) // 2
        y = (scr_h - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(1040, 580)

        self._set_app_icon()

        try:
            self.state("zoomed")
        except Exception:
            self.deiconify()
        self.deiconify()

        # Empty workspace until a document is opened: no starter design, empty XML editor.
        self.refresh_tree_view()
        self.update_live_preview()
        self.set_message("Ready", level="idle")

        self.protocol("WM_DELETE_WINDOW", self.on_close_request)
        self.bind("<Control-s>", lambda _e: (self.on_save(), "break")[1])
        self.bind("<Control-S>", lambda _e: (self.on_save_as(), "break")[1])
        self.bind("<Control-Shift-s>", lambda _e: (self.on_save_as(), "break")[1])
        self.bind("<Control-Shift-S>", lambda _e: (self.on_save_as(), "break")[1])

        if initial_file and os.path.isfile(initial_file):
            self.after_idle(lambda p=initial_file: self.load_office_file(p))

    # =========================================================================
    # INITIALIZATION & THEME
    # =========================================================================
    def _set_app_icon(self) -> None:
        ico_file = resource_path("assets/app.ico")
        if not os.path.exists(ico_file):
            return
        try:
            self.iconbitmap(ico_file)
        except Exception:
            pass

    def _build_tree_action_icons(self) -> None:
        """Pre-render per-row `[action] + icon` composite sprites for resting and borderless hover states."""
        size = self._tree_icon_size
        dots_w = size  # clean 1:1 square matching node icon proportions
        gap = max(5, round(size * 0.25))
        self._row_dots_w = dots_w

        raw_imgs = UIIconVault.get_images(size)
        base_action = raw_imgs["action_menu"]
        hover_bg = tuple(int(_TREE_HOVER_BTN_BG[i : i + 2], 16) for i in (1, 3, 5)) + (255,)

        def tint_icon(src: Image.Image, rgb: tuple[int, int, int]) -> Image.Image:
            tinted = Image.new("RGBA", src.size, (*rgb, 0))
            tinted.putalpha(src.getchannel("A"))
            return tinted

        def make_action_badge(hover: bool) -> Image.Image:
            badge = Image.new("RGBA", (dots_w, size), hover_bg if hover else (0, 0, 0, 0))
            glyph_rgb = (3, 105, 161) if hover else (148, 163, 184)  # C_ACCENT vs subtle Slate 400
            glyph = tint_icon(base_action, glyph_rgb)
            badge.alpha_composite(glyph, (0, 0))
            return badge

        badge_norm = make_action_badge(False)
        badge_hover = make_action_badge(True)
        total_w = dots_w + gap + size
        self._tree_row_icons: dict[str, ImageTk.PhotoImage] = {}
        self._tree_row_hover_icons: dict[str, ImageTk.PhotoImage] = {}
        for key, pil_ico in raw_imgs.items():
            for dst, badge in (
                (self._tree_row_icons, badge_norm),
                (self._tree_row_hover_icons, badge_hover),
            ):
                canvas = Image.new("RGBA", (total_w, size), (0, 0, 0, 0))
                canvas.paste(badge, (0, 0), badge)
                canvas.paste(pil_ico, (dots_w + gap, 0), pil_ico)
                dst[key] = ImageTk.PhotoImage(canvas, master=self)

    def register_custom_icon(self, icon_id: str, data: bytes) -> None:
        """Register a custom PNG icon (written to customUI/images on Save)."""
        self.custom_icons[icon_id] = data
        self._refresh_document_status()

    def remove_custom_icon(self, icon_id: str) -> None:
        """Remove a custom PNG icon and clear references from the model."""
        self.custom_icons.pop(icon_id, None)

        def clear_ref(node: RibbonNode) -> None:
            if node.attributes.get("image") == icon_id:
                node.attributes.pop("image", None)
            for c in node.children:
                clear_ref(c)

        clear_ref(self.ribbon_model)
        self.refresh_tree_view()
        self.sync_model_to_code()
        self.set_message(f"Removed custom PNG icon: {icon_id}", level="idle")

    def _build_combobox_theme_assets(self) -> None:
        """Create 9-slice 1px borders and anti-aliased chevron icons for Flat TCombobox."""
        def _make_border(border_hex: str) -> tk.PhotoImage:
            img = tk.PhotoImage(master=self, width=8, height=8)
            img.put(border_hex, to=(0, 0, 8, 8))
            img.put(C_BG_CARD, to=(1, 1, 7, 7))
            return img

        self._img_combo_border = _make_border(C_BORDER)
        self._img_combo_border_hover = _make_border(C_BORDER_HOVER)
        self._img_combo_border_focus = _make_border(C_BORDER_FOCUS)

        def _make_chevron(stroke_hex: str, aa_hex: str) -> tk.PhotoImage:
            img = tk.PhotoImage(master=self, width=16, height=14)
            img.put(C_BG_CARD, to=(0, 0, 16, 14))
            pts = (
                (3, 4), (4, 5), (5, 6), (6, 7), (7, 8),
                (8, 8), (9, 7), (10, 6), (11, 5), (12, 4),
            )
            for x, y in pts:
                img.put(aa_hex, to=(x, y - 1, x + 1, y))
                img.put(aa_hex, to=(x, y + 2, x + 1, y + 3))
            for x, y in pts:
                img.put(stroke_hex, to=(x, y, x + 1, y + 2))
            return img

        self._img_chevron_normal = _make_chevron(C_TEXT_MUTED, C_BORDER_HOVER)
        self._img_chevron_hover = _make_chevron(C_TEXT_PRIMARY, C_BTN_DISABLED_FG)
        self._img_chevron_active = _make_chevron(C_ACCENT, C_ACCENT)

    def _init_theme(self) -> None:
        self._build_combobox_theme_assets()
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        try:
            style.layout(
                "Treeview.Item",
                [
                    (
                        "Treeitem.padding",
                        {
                            "sticky": "nswe",
                            "children": [
                                ("Treeitem.image", {"side": "left", "sticky": ""}),
                                ("Treeitem.text", {"sticky": "nswe"}),
                            ],
                        },
                    )
                ],
            )
        except tk.TclError:
            pass
        style.configure(
            "Treeview",
            background=C_TREE_BG,
            foreground=C_TREE_FG,
            fieldbackground=C_TREE_BG,
            bordercolor=C_TREE_BG,
            rowheight=_TREE_ROW_HEIGHT,
            indent=18,
            font=("Segoe UI", 10),
            borderwidth=0,
            relief="flat",
        )
        style.map(
            "Treeview",
            background=[("selected", C_TREE_SEL_BG)],
            foreground=[("selected", C_TREE_SEL_FG)],
        )

        # Flat table headings synced with the Slate & Sky Light design
        style.configure(
            "Treeview.Heading",
            background="#f1f5f9",
            foreground=C_TEXT_SECONDARY,
            bordercolor=C_BORDER,
            lightcolor="#f1f5f9",
            darkcolor=C_BORDER,
            borderwidth=1,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padding=(8, 6),
        )
        style.map(
            "Treeview.Heading",
            background=[("active", "#e2e8f0"), ("pressed", "#cbd5e1")],
            lightcolor=[("active", "#e2e8f0"), ("pressed", "#cbd5e1")],
            relief=[("active", "flat"), ("pressed", "flat")],
        )

        # Custom 9-slice Flat TCombobox matching msstore_downloader (hover/focus/pressed)
        try:
            style.element_create(
                "FlatCombo.border",
                "image",
                self._img_combo_border,
                ("pressed", self._img_combo_border_focus),
                ("focus", self._img_combo_border_focus),
                ("hover", self._img_combo_border_hover),
                border=(1, 1, 1, 1),
                sticky="nswe",
            )
            style.element_create(
                "FlatCombo.downarrow",
                "image",
                self._img_chevron_normal,
                ("pressed", self._img_chevron_active),
                ("focus", self._img_chevron_active),
                ("hover", self._img_chevron_hover),
                sticky="e",
                padding=(2, 0, 5, 0),
            )
        except tk.TclError:
            pass
        style.layout(
            "TCombobox",
            [
                (
                    "FlatCombo.border",
                    {
                        "sticky": "nswe",
                        "children": [
                            ("FlatCombo.downarrow", {"side": "right", "sticky": "ns"}),
                            (
                                "Combobox.padding",
                                {
                                    "sticky": "nswe",
                                    "children": [
                                        ("Combobox.textarea", {"sticky": "nswe"}),
                                    ],
                                },
                            ),
                        ],
                    },
                )
            ],
        )
        style.configure(
            "TCombobox",
            fieldbackground=C_BG_CARD,
            background=C_BG_CARD,
            foreground=C_TEXT_PRIMARY,
            padding=(8, 2, 4, 2),
        )
        style.map(
            "TCombobox",
            foreground=[
                ("readonly", "focus", C_TEXT_PRIMARY),
                ("readonly", C_TEXT_PRIMARY),
            ],
            fieldbackground=[
                ("readonly", "focus", C_BG_CARD),
                ("readonly", C_BG_CARD),
            ],
            selectbackground=[
                ("readonly", "focus", C_BG_CARD),
                ("readonly", C_BG_CARD),
            ],
            selectforeground=[
                ("readonly", "focus", C_TEXT_PRIMARY),
                ("readonly", C_TEXT_PRIMARY),
            ],
        )
        style.configure(
            "ComboboxPopdownFrame",
            background=C_BORDER,
            bordercolor=C_BORDER,
            lightcolor=C_BORDER,
            darkcolor=C_BORDER,
            relief="flat",
            borderwidth=1,
        )
        self.option_add("*TCombobox*Listbox.font", ("Segoe UI", 9))
        self.option_add("*TCombobox*Listbox.background", C_BG_CARD)
        self.option_add("*TCombobox*Listbox.foreground", C_TEXT_PRIMARY)
        self.option_add("*TCombobox*Listbox.selectBackground", C_SEL_BG)
        self.option_add("*TCombobox*Listbox.selectForeground", C_SEL_FG)
        self.option_add("*TCombobox*Listbox.relief", "flat")
        self.option_add("*TCombobox*Listbox.borderWidth", 0)
        self.option_add("*TCombobox*Listbox.highlightThickness", 1)
        self.option_add("*TCombobox*Listbox.highlightBackground", C_BORDER)
        self.option_add("*TCombobox*Listbox.highlightColor", C_BORDER)
        self.option_add("*TCombobox*Listbox.activestyle", "none")

        for s_name in ("TScrollbar", "Vertical.TScrollbar", "Horizontal.TScrollbar"):
            style.configure(
                s_name,
                troughcolor=C_BG_CARD,
                background="#b8c4d4",
                bordercolor=C_BG_CARD,
                arrowcolor="#475569",
                arrowsize=_SCROLLBAR_SIZE,  # clam: also the bar's thickness
                gripcount=0,
            )
            style.map(s_name, background=[("active", "#94a3b8"), ("pressed", "#64748b")])

    # =========================================================================
    # MAIN LAYOUT CONSTRUCTION
    # =========================================================================
    def _build_ui(self) -> None:
        self._build_menubar()

        self.main_container = tk.Frame(self, bg=C_BG_WINDOW, padx=12, pady=0)
        self.main_container.pack(fill="both", expand=True)

        self._build_status_line()
        self._build_workspace()

    def _build_menubar(self) -> None:
        """
        Slate & Sky menu bar: plain-text top-level items (File / Edit / Insert / XML / Tools)
        with hover-switching when open, and FlatPopupMenu dropdowns with crisp icons and
        translucent dimmed disabled icons.
        """
        menubar = FlatMenuBar(self)
        menubar.pack(side="top", fill="x")

        self.menubar = menubar
        self._menus: dict[str, FlatPopupMenu] = {}

        def make_menu() -> FlatPopupMenu:
            return FlatPopupMenu(self)

        def icon_opts(icon_key: str) -> dict[str, object]:
            return {
                "image": self.ui_icons[icon_key],
                "disabled_image": self.ui_disabled_icons[icon_key],
            }

        def menu(title: str, refresh=None) -> FlatPopupMenu:
            m = menubar.add_menu(title, postcommand=refresh)
            self._menus[title] = m
            return m

        m = menu("File", self._refresh_file_menu)
        m.add_command(label="Open...", accelerator="Ctrl+O", command=self.on_open_file, **icon_opts("open_file"))
        self._recent_menu = make_menu()
        m.add_cascade(label="Open Recent", menu=self._recent_menu, **icon_opts("open_file"))
        m.add_command(label="Close", accelerator="Ctrl+W", command=self.on_close_document, **icon_opts("clear"))
        m.add_command(label="Save", accelerator="Ctrl+S", command=self.on_save, **icon_opts("save"))
        m.add_command(label="Save As...", accelerator="Ctrl+Shift+S", command=self.on_save_as, **icon_opts("save"))
        m.add_separator()
        m.add_command(label="Test in Office", accelerator="F9", command=self.on_test_in_office, **icon_opts("vba_scan"))
        m.add_command(label="Restore Session Backup...", command=self.on_restore_backup, **icon_opts("sync"))
        m.add_separator()
        m.add_command(label="Remove Custom UI...", command=self.on_remove_custom_ui, **icon_opts("delete"))
        m.add_separator()
        m.add_command(label="Exit", command=self.on_close_request, **icon_opts("clear"))

        m = menu("Edit", self._refresh_edit_menu)  # acts on the row selected in the tree
        m.add_command(label="Undo Tree Edit", accelerator="Ctrl+Z", command=self.on_tree_undo, **icon_opts("sync"))
        m.add_command(label="Redo Tree Edit", accelerator="Ctrl+Y", command=self.on_tree_redo, **icon_opts("sync"))
        m.add_separator()
        m.add_command(label="Duplicate", accelerator="Ctrl+D", command=self.on_duplicate_node, **icon_opts("copy"))
        m.add_command(label="Copy Node", accelerator="Ctrl+C", command=self.on_copy_node, **icon_opts("copy"))
        m.add_command(label="Paste Node", accelerator="Ctrl+V", command=self.on_paste_node, **icon_opts("insert_after"))
        m.add_separator()
        m.add_command(label="Rename Label...", accelerator="F2", command=self.on_ctx_rename, **icon_opts("rename"))
        m.add_command(label="Change XML ID...", command=self.on_ctx_change_id, **icon_opts("editbox"))
        m.add_separator()
        m.add_command(label="Move Up", accelerator="Alt+Up", command=self.on_move_up, **icon_opts("move_up"))
        m.add_command(label="Move Down", accelerator="Alt+Down", command=self.on_move_down, **icon_opts("move_down"))
        m.add_separator()
        m.add_command(label="Delete", accelerator="Del", command=self.on_ctx_delete, **icon_opts("delete"))

        m = menu("Insert", self._refresh_insert_menu)
        m.add_command(label="New Custom Tab...", command=self.on_add_tab, **icon_opts("add_tab"))
        m.add_command(label="New Group in Built-in Tab...", command=self.on_add_builtin_group, **icon_opts("tab_builtin"))
        m.add_command(label="Add Group inside Tab...", command=self.on_add_group, **icon_opts("add_group"))
        controls = make_menu()
        for label, icon_key, command in (
            ("Button...", "button", self.on_add_button),
            ("DropDown...", "dropdown", self.on_add_dropdown),
            ("EditBox...", "editbox", self.on_add_editbox),
            ("Separator", "separator", self.on_add_separator),
            ("Menu...", "menu", self.on_add_menu),
            ("CheckBox...", "checkbox", lambda: self.on_add_special_control("checkBox")),
            ("ToggleButton...", "togglebutton", lambda: self.on_add_special_control("toggleButton")),
        ):
            controls.add_command(label=label, command=command, **icon_opts(icon_key))
        m.add_cascade(label="Insert Control", menu=controls, **icon_opts("add_button"))
        m.add_separator()
        templates = make_menu()
        for tpl_key, (tpl_title, _tpl_xml) in STARTER_TEMPLATES.items():
            templates.add_command(
                label=tpl_title,
                command=lambda k=tpl_key: self.on_apply_template(k),
                **icon_opts("star"),
            )
        m.add_cascade(label="Apply Starter Template", menu=templates, **icon_opts("star"))

        m = menu("XML")
        m.add_command(label="Sync to Visual", accelerator="F5", command=self.on_sync_xml_to_model, **icon_opts("sync"))
        m.add_command(label="Validate Schema", accelerator="F7", command=self.on_validate_xml, **icon_opts("validate"))
        m.add_command(label="Format XML", accelerator="Ctrl+Shift+F", command=self.on_format_xml, **icon_opts("jump_xml"))
        schema_menu = make_menu()
        self._xml_schema_menu = schema_menu
        schema_menu.add_radiobutton(
            label="Office 2010+ (customUI14.xml)",
            variable=self._xml_version_var,
            value=OFFICE_2010_NS,
            command=lambda: self.on_switch_xml_version(OFFICE_2010_NS),
        )
        schema_menu.add_radiobutton(
            label="Office 2007 (customUI.xml)",
            variable=self._xml_version_var,
            value=OFFICE_2007_NS,
            command=lambda: self.on_switch_xml_version(OFFICE_2007_NS),
        )
        m.add_cascade(label="CustomUI Version", menu=schema_menu, **icon_opts("shield"))
        m.add_separator()
        m.add_command(label="Find in XML...", accelerator="Ctrl+F", command=self.on_find_xml, **icon_opts("search"))
        m.add_command(label="Replace in XML...", accelerator="Ctrl+H", command=self.on_replace_xml, **icon_opts("rename"))
        m.add_command(label="Go to Line...", accelerator="Ctrl+G", command=self.on_go_to_line, **icon_opts("insert_after"))
        m.add_separator()
        m.add_command(label="Import XML File...", command=self.on_import_xml_file, **icon_opts("open_file"))
        m.add_command(label="Export XML File...", command=self.on_export_xml_file, **icon_opts("save"))
        m.add_command(label="Copy XML", command=self.on_copy_xml, **icon_opts("copy"))

        m = menu("Tools", self._refresh_tools_menu)
        m.add_command(label="Live Preview", command=self.open_live_preview, **icon_opts("group"))
        m.add_command(label="Test in Office", accelerator="F9", command=self.on_test_in_office, **icon_opts("vba_scan"))
        m.add_separator()
        m.add_command(label="Macro Manager...", command=self.open_macro_manager, **icon_opts("macro"))
        m.add_separator()
        m.add_command(label="Manage Icons...", command=self.on_open_custom_icons, **icon_opts("image"))

        # Shortcuts (F2 / Alt+Up / Alt+Down / Del stay on the tree: they act on its row).
        for seq, action in (
            ("<Control-o>", self.on_open_file),
            ("<Control-O>", self.on_open_file),
            ("<Control-w>", self.on_close_document),
            ("<Control-W>", self.on_close_document),
            ("<F5>", self.on_sync_xml_to_model),
            ("<F7>", self.on_validate_xml),
            ("<F9>", self.on_test_in_office),
            ("<Control-f>", self.on_find_xml),
            ("<Control-F>", self.on_find_xml),
            ("<Control-Shift-f>", self.on_format_xml),
            ("<Control-Shift-F>", self.on_format_xml),
            ("<Control-h>", self.on_replace_xml),
            ("<Control-H>", self.on_replace_xml),
            ("<Control-g>", self.on_go_to_line),
            ("<Control-G>", self.on_go_to_line),
        ):
            self.bind(seq, lambda _e, a=action: (a(), "break")[1])

    def _set_menu_states(self, title: str, states: dict[str, bool]) -> None:
        menu = self._menus[title]
        for label, enabled in states.items():
            menu.entryconfigure(label, state="normal" if enabled else "disabled")

    def _refresh_file_menu(self) -> None:
        has_doc = self.work_copy is not None
        has_backup = bool(
            has_doc
            and self.work_copy is not None
            and list_session_backups(self.work_copy.source_path)
        )
        self._recent_menu.delete(0, "end")
        recents = get_recent_files(existing_only=True)
        if recents:
            for idx, r_path in enumerate(recents[:10], start=1):
                ext = os.path.splitext(r_path)[1].lower()
                if ext.startswith(".doc") or ext.startswith(".dot"):
                    r_ico = "office_word"
                elif ext.startswith(".ppt") or ext.startswith(".pot"):
                    r_ico = "office_powerpoint"
                elif ext.startswith(".xls"):
                    r_ico = "office_excel"
                else:
                    r_ico = "open_file"
                self._recent_menu.add_command(
                    label=f"{idx}. {os.path.basename(r_path)}  ({os.path.dirname(r_path)})",
                    image=self.ui_icons[r_ico],
                    disabled_image=self.ui_disabled_icons[r_ico],
                    compound="left",
                    command=lambda p=r_path: self._open_recent_file(p),
                )
            self._recent_menu.add_separator()
            self._recent_menu.add_command(
                label="Clear Recent Files",
                image=self.ui_icons["clear"],
                disabled_image=self.ui_disabled_icons["clear"],
                compound="left",
                command=lambda: (
                    clear_recent_files(),
                    self.set_message("Cleared recent files list.", level="idle"),
                ),
            )
        else:
            self._recent_menu.add_command(label="(No recent files)", state="disabled")

        self._set_menu_states(
            "File",
            {
                "Close": has_doc,
                "Save": has_doc,
                "Save As...": has_doc,
                "Test in Office": has_doc,
                "Restore Session Backup...": has_backup,
                "Remove Custom UI...": has_doc,
            },
        )

    def _refresh_edit_menu(self) -> None:
        node = self.selected_node
        is_node = node is not None
        builtin_tab = is_node and node.node_type == "tab" and "idMso" in node.attributes
        fixed_id = is_node and ("idMso" in node.attributes or "idQ" in node.attributes)
        self._set_menu_states(
            "Edit",
            {
                "Undo Tree Edit": bool(self._tree_undo_stack),
                "Redo Tree Edit": bool(self._tree_redo_stack),
                "Duplicate": is_node and not builtin_tab,
                "Copy Node": is_node,
                "Paste Node": self._clipboard_node is not None,
                "Rename Label...": is_node
                and not builtin_tab
                and node.node_type not in ("separator", "menuSeparator"),
                "Change XML ID...": is_node and not fixed_id,
                "Move Up": is_node,
                "Move Down": is_node,
                "Delete": is_node,
            },
        )

    def _refresh_insert_menu(self) -> None:
        has_doc = self.work_copy is not None
        self._set_menu_states(
            "Insert",
            {
                "New Custom Tab...": has_doc,
                "New Group in Built-in Tab...": has_doc,
                "Add Group inside Tab...": self._get_target_tab() is not None,
                "Insert Control": self._get_target_group() is not None,
            },
        )

    def _refresh_tools_menu(self) -> None:
        has_doc = self.work_copy is not None
        self._set_menu_states(
            "Tools",
            {
                "Test in Office": has_doc,
                "Macro Manager...": has_doc,
                "Manage Icons...": has_doc,
            },
        )

    def _build_status_line(self) -> None:
        """
        One status line on the window background (no card): actions, progress, results and
        errors - never a second line. A message's detail (paths, error text) shows on hover.
        """
        row = tk.Frame(self.main_container, bg=C_BG_WINDOW)
        row.pack(fill="x", pady=(6, 6))
        self.lbl_status = tk.Label(
            row,
            text="Ready",
            font=FONT_UI_BODY,
            bg=C_BG_WINDOW,
            fg=C_TEXT_SECONDARY,
            anchor="w",
            width=1,  # never widens the window: long text is clipped at the right edge
        )
        self.lbl_status.pack(side="left", fill="x", expand=True)
        self.lbl_status.bind("<Button-1>", self._on_status_click)
        attach_tooltip(self.lbl_status, lambda: self._message_detail)

    def _on_status_click(self, _event=None) -> None:
        if hasattr(self, "xml_pane") and self.xml_pane.error_lines:
            self.xml_pane.jump_to_first_error()

    def _make_header_chip(
        self,
        parent: tk.Widget,
        text: str,
        command,
        *,
        tooltip: str | None = None,
    ) -> StudioButton:
        """Create a studio-height clickable header action button outside the tree / XML card frames."""
        return create_studio_button(
            parent,
            text,
            command,
            tooltip=tooltip,
            variant="chip",
        )

    @staticmethod
    def _set_header_chip_enabled(btn: StudioButton, enabled: bool, *, accent: bool = False) -> None:
        btn.set_variant("primary" if (enabled and accent) else "chip")
        btn.config(state="normal" if enabled else "disabled")

    def open_document_menu(self, event=None) -> str:
        """Open the document context menu (keyboard Menu / Shift+F10 or tree document row)."""
        if event is not None and hasattr(event, "x_root") and hasattr(event, "y_root"):
            x_root, y_root = int(event.x_root), int(event.y_root)
        else:
            anchor = self.tree_header
            x_root = anchor.winfo_rootx()
            y_root = anchor.winfo_rooty() + anchor.winfo_height() + 2
        show_document_context_menu(self, x_root, y_root)
        return "break"

    def _set_all_tree_open(self, open_state: bool) -> None:
        """Expand or collapse every container node under the Document root."""
        def _walk(parent_iid: str) -> None:
            for iid in self.tree.get_children(parent_iid):
                if self.tree.get_children(iid):
                    if iid in (self._file_row_id, self._doc_row_id):
                        self.tree.item(iid, open=True)
                        _walk(iid)
                        continue
                    if open_state:
                        self.tree.item(iid, open=True)
                    _walk(iid)
                    if not open_state:
                        self.tree.item(iid, open=False)

        _walk("")
        if hasattr(self, "tree_gutter"):
            self.tree_gutter.schedule_redraw()

    def on_expand_all(self) -> None:
        """Expand all nodes in the Visual Ribbon Explorer tree."""
        self._set_all_tree_open(True)

    def on_collapse_all(self) -> None:
        """Collapse all nodes in the Visual Ribbon Explorer tree."""
        self._set_all_tree_open(False)

    def _build_workspace(self) -> None:
        # Explorer | Code panes with a draggable splitter. Default 30 / 70; after a drag the
        # chosen ratio is kept when the window is resized. Each pane has a minimum width.
        self._split_ratio = _SPLIT_DEFAULT_RATIO
        self._split_last_width = 0
        self._split_after_id: str | None = None
        self.workspace = tk.PanedWindow(
            self.main_container,
            orient="horizontal",
            bg=C_BG_WINDOW,
            bd=0,
            sashwidth=_SPLIT_SASH_WIDTH,
            sashrelief="flat",
            sashcursor="sb_h_double_arrow",
            showhandle=False,
            opaqueresize=True,
        )
        self.workspace.pack(fill="both", expand=True)
        self.workspace.bind("<Configure>", self._apply_split_ratio, add="+")
        self.workspace.bind("<ButtonRelease-1>", self._remember_split_ratio, add="+")

        # Left Pane: Top-left Document Header (outside tree_card) + Visual Ribbon Explorer card
        self.left_pane = tk.Frame(
            self.workspace,
            bg=C_BG_WINDOW,
            highlightthickness=0,
            padx=0,
            pady=0,
            cursor="arrow",
        )
        self.workspace.add(self.left_pane, minsize=_SPLIT_LEFT_MIN, stretch="always")

        self.tree_header = tk.Frame(self.left_pane, bg=C_BG_WINDOW)
        self.tree_header.pack(side="top", fill="x", pady=(0, 5))

        self.chip_tree_open = self._make_header_chip(
            self.tree_header, "Open", self.on_open_file, tooltip="Open Office document (Ctrl+O)"
        )
        self.chip_tree_open.pack(side="left", padx=(0, 6))

        self.chip_tree_save = self._make_header_chip(
            self.tree_header, "Save", self.on_save, tooltip="Save changes to output file (Ctrl+S)"
        )
        self.chip_tree_save.pack(side="left", padx=(0, 6))

        self.chip_tree_close = self._make_header_chip(
            self.tree_header, "Close", self.on_close_document, tooltip="Close current document (Ctrl+W)"
        )
        self.chip_tree_close.pack(side="left")

        self._left_split_ratio = _LEFT_SPLIT_DEFAULT_RATIO
        self._left_split_last_height = 0
        self._left_split_after_id: str | None = None
        self.left_split = tk.PanedWindow(
            self.left_pane,
            orient="vertical",
            bg=C_BG_WINDOW,
            bd=0,
            sashwidth=_LEFT_SPLIT_SASH_WIDTH,
            sashrelief="flat",
            sashcursor="sb_v_double_arrow",
            showhandle=False,
            opaqueresize=True,
        )
        self.left_split.pack(side="top", fill="both", expand=True)
        self.left_split.bind("<Configure>", self._apply_left_split_ratio, add="+")
        self.left_split.bind("<ButtonRelease-1>", self._remember_left_split_ratio, add="+")

        self.tree_card = tree_card = tk.Frame(
            self.left_split,
            bg=C_BG_CARD,
            highlightbackground=C_BORDER,
            highlightthickness=1,
            cursor="arrow",
        )
        self.left_split.add(tree_card, minsize=_LEFT_SPLIT_TOP_MIN, stretch="always")

        self.tree = ttk.Treeview(
            tree_card,
            show="tree",
            selectmode="browse",
        )
        self.tree.column("#0", stretch=True, minwidth=180)
        self.tree_gutter = TreeGutter(tree_card, studio=self, tree=self.tree)
        self.tree_scroll = ttk.Scrollbar(
            tree_card, orient="vertical", command=self.tree.yview, style="Vertical.TScrollbar"
        )
        self.tree.configure(yscrollcommand=self._on_tree_yscroll)

        self.tree_gutter.pack(side="left", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree_scroll.pack(side="right", fill="y")

        self._empty_state_frame = tk.Frame(tree_card, bg=C_BG_CARD, padx=16, pady=12)
        tk.Label(
            self._empty_state_frame,
            text="No Document Open",
            font=FONT_UI_BODY_BOLD,
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            anchor="center",
        ).pack(fill="x", pady=(0, 4))
        tk.Label(
            self._empty_state_frame,
            text="Open an Office file (.xlsm, .docx, .pptx) or paste CustomUI XML to start.",
            font=FONT_UI_BODY,
            bg=C_BG_CARD,
            fg=C_TEXT_MUTED,
            justify="center",
            wraplength=220,
        ).pack(fill="x", pady=(0, 10))
        create_studio_button(
            self._empty_state_frame,
            "Open Office File...",
            self.on_open_file,
            primary=True,
        ).pack()
        self._empty_recents_frame = tk.Frame(self._empty_state_frame, bg=C_BG_CARD)
        self._empty_recents_frame.pack(fill="x", pady=(10, 0))

        self.properties_inspector = PropertiesInspector(self.left_split, studio=self)
        self.inspector_card = self.properties_inspector.card
        self.left_split.add(
            self.properties_inspector, minsize=_LEFT_SPLIT_BOTTOM_MIN, stretch="always"
        )

        self.tree.tag_configure("row_hover", background=C_TREE_HOVER_BG)
        self.hover_tooltip = SmartHoverTooltip(self.tree)

        self.tree.bind("<Configure>", lambda _e: self.tree_gutter.schedule_redraw(), add="+")
        self.tree.bind("<<TreeviewOpen>>", lambda _e: self.tree_gutter.schedule_redraw(), add="+")
        self.tree.bind("<<TreeviewClose>>", lambda _e: self.tree_gutter.schedule_redraw(), add="+")
        self.tree.bind("<Motion>", self._on_tree_motion)
        self.tree.bind("<Leave>", self._on_tree_leave)
        self.tree.bind("<Button-3>", self._on_tree_right_click)
        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.tree.bind("<F2>", lambda e: self.on_ctx_rename())
        self.tree.bind("<Delete>", lambda e: self.on_ctx_delete())
        self.tree.bind("<Alt-Up>", lambda e: self.on_move_up())
        self.tree.bind("<Alt-Down>", lambda e: self.on_move_down())
        self.tree.bind("<Control-z>", lambda e: (self.on_tree_undo(), "break")[1])
        self.tree.bind("<Control-Z>", lambda e: (self.on_tree_undo(), "break")[1])
        self.tree.bind("<Control-y>", lambda e: (self.on_tree_redo(), "break")[1])
        self.tree.bind("<Control-Y>", lambda e: (self.on_tree_redo(), "break")[1])
        self.tree.bind("<Control-d>", lambda e: (self.on_duplicate_node(), "break")[1])
        self.tree.bind("<Control-D>", lambda e: (self.on_duplicate_node(), "break")[1])
        self.tree.bind("<Control-c>", lambda e: (self.on_copy_node(), "break")[1])
        self.tree.bind("<Control-C>", lambda e: (self.on_copy_node(), "break")[1])
        self.tree.bind("<Control-v>", lambda e: (self.on_paste_node(), "break")[1])
        self.tree.bind("<Control-V>", lambda e: (self.on_paste_node(), "break")[1])
        self.tree.bind("<Double-Button-1>", self._on_tree_double_click)
        self.tree.bind("<Button-1>", self._on_tree_click)
        self.tree.bind("<B1-Motion>", self._on_tree_drag_motion)
        self.tree.bind("<ButtonRelease-1>", self._on_tree_drag_release)
        for seq in ("<Shift-F10>", "<App>"):  # keyboard: open the selected row's menu
            self.tree.bind(seq, self._on_tree_menu_key)
        self.tree.bindtags((_TREE_TIP_GUARD_TAG,) + self.tree.bindtags())
        for seq in ("<ButtonPress>", "<MouseWheel>", "<KeyPress>"):
            self.tree.bind_class(_TREE_TIP_GUARD_TAG, seq, self._suppress_tree_tooltip)

        # Right Pane: Top-left XML File Header (outside xml_pane) + Code Editor card
        self.right_pane = tk.Frame(
            self.workspace,
            bg=C_BG_WINDOW,
            highlightthickness=0,
            padx=0,
            pady=0,
            cursor="arrow",
        )
        self.workspace.add(self.right_pane, minsize=_SPLIT_RIGHT_MIN, stretch="always")

        self.xml_header = tk.Frame(self.right_pane, bg=C_BG_WINDOW)
        self.xml_header.pack(side="top", fill="x", pady=(0, 5))

        self.chip_xml_find = self._make_header_chip(
            self.xml_header, "Find", self.on_find_xml, tooltip="Find in XML (Ctrl+F)"
        )
        self.chip_xml_find.pack(side="left", padx=(0, 6))
        self.chip_xml_replace = self._make_header_chip(
            self.xml_header, "Replace", self.on_replace_xml, tooltip="Find and Replace in XML (Ctrl+H)"
        )
        self.chip_xml_replace.pack(side="left", padx=(0, 6))
        self.chip_xml_goto = self._make_header_chip(
            self.xml_header, "Go to Line", self.on_go_to_line, tooltip="Jump to XML line number (Ctrl+G)"
        )
        self.chip_xml_goto.pack(side="left", padx=(0, 6))
        self.chip_xml_format = self._make_header_chip(
            self.xml_header, "Format", self.on_format_xml, tooltip="Format XML indentation (Ctrl+Shift+F)"
        )
        self.chip_xml_format.pack(side="left", padx=(0, 6))
        self.chip_xml_validate = self._make_header_chip(
            self.xml_header, "Validate", self.on_validate_xml, tooltip="Validate RibbonX XML schema (F7)"
        )
        self.chip_xml_validate.pack(side="left", padx=(0, 6))
        self.chip_xml_sync = self._make_header_chip(
            self.xml_header,
            "Sync",
            lambda: self.on_sync_xml_to_model(quiet=True),
            tooltip="Sync XML edits to Visual Tree (F5)",
        )
        self.chip_xml_sync.pack(side="left")

        self.xml_pane = XmlEditorPane(self.right_pane)
        self.xml_pane._studio = self
        self.xml_pane.pack(side="top", fill="both", expand=True)
        self.txt_xml = self.xml_pane.txt_xml

        for seq in ("<KeyRelease>", "<<Paste>>"):
            self.txt_xml.bind(seq, lambda _e: self._schedule_xml_check(), add="+")
        for seq in ("<Control-o>", "<Control-O>"):  # Text's own Ctrl+O inserts a newline
            self.txt_xml.bind(seq, lambda _e: (self.on_open_file(), "break")[1])

    def _split_position_for(self, width: int, ratio: float) -> int:
        """Sash x for `ratio`, clamped so both panes keep their minimum width."""
        x = int(width * ratio)
        upper = width - _SPLIT_RIGHT_MIN - _SPLIT_SASH_WIDTH
        return max(_SPLIT_LEFT_MIN, min(x, upper)) if upper >= _SPLIT_LEFT_MIN else _SPLIT_LEFT_MIN

    def _apply_split_ratio(self, _event=None) -> None:
        """Keep the Explorer : code split at the current ratio when the window width changes."""
        width = self.workspace.winfo_width()
        if width <= 1 or width == self._split_last_width:
            return  # not laid out yet, or a height-only change: never fight a drag
        self._split_last_width = width
        # PanedWindow re-arranges its panes at idle time after a resize; place the sash after
        # that pass, otherwise the arrangement overwrites it.
        x = self._split_position_for(width, self._split_ratio)
        if self._split_after_id is not None:
            try:
                self.after_cancel(self._split_after_id)
            except tk.TclError:
                pass
        self._split_after_id = self.after_idle(
            lambda: (setattr(self, "_split_after_id", None), self.workspace.sash_place(0, x, 1))
        )

    def _remember_split_ratio(self, _event=None) -> None:
        """After the user drags the splitter, keep that ratio for later window resizes."""
        width = self.workspace.winfo_width()
        if width > 1:
            self._split_ratio = self.workspace.sash_coord(0)[0] / width

    def _left_split_position_for(self, height: int, ratio: float) -> int:
        y = int(height * ratio)
        upper = height - _LEFT_SPLIT_BOTTOM_MIN - _LEFT_SPLIT_SASH_WIDTH
        return max(_LEFT_SPLIT_TOP_MIN, min(y, upper)) if upper >= _LEFT_SPLIT_TOP_MIN else _LEFT_SPLIT_TOP_MIN

    def _apply_left_split_ratio(self, _event=None) -> None:
        height = self.left_split.winfo_height()
        if height <= 1 or height == self._left_split_last_height:
            return
        self._left_split_last_height = height
        y = self._left_split_position_for(height, self._left_split_ratio)
        if self._left_split_after_id is not None:
            try:
                self.after_cancel(self._left_split_after_id)
            except tk.TclError:
                pass
        self._left_split_after_id = self.after_idle(
            lambda: (
                setattr(self, "_left_split_after_id", None),
                self.left_split.sash_place(0, 1, y) if self.left_split.winfo_exists() else None,
            )
        )

    def _remember_left_split_ratio(self, _event=None) -> None:
        height = self.left_split.winfo_height()
        if height > 1:
            self._left_split_ratio = self.left_split.sash_coord(0)[1] / height

    def set_message(self, text: str, level: str = "idle", detail: str = "") -> None:
        """Show a one-line status message colored by level; `detail` is shown on hover only."""
        resolved_level = level if level in self._MESSAGE_COLORS else "idle"
        one_line = " · ".join(part.strip() for part in (text or "").splitlines() if part.strip())
        self._message_text = one_line or "Ready"
        self._message_detail = (detail or "").strip()
        if hasattr(self, "lbl_status"):
            has_err_jump = (
                resolved_level in ("error", "warning")
                and hasattr(self, "xml_pane")
                and bool(self.xml_pane.error_lines)
            )
            self.lbl_status.config(
                text=self._message_text,
                fg=self._MESSAGE_COLORS[resolved_level],
                cursor="hand2" if has_err_jump else "arrow",
            )

    # =========================================================================
    # WRAPPERS & LIVE PREVIEW / HIGHLIGHT SYNC
    # =========================================================================
    def highlight_xml_syntax(self) -> None:
        self.xml_pane.highlight_syntax()

    def open_live_preview(self) -> None:
        """Show the Live Preview window (one window, drawn from the XML Editor)."""
        dlg = self._preview_dialog
        if dlg is not None and dlg.winfo_exists():
            dlg.deiconify()
            self.update_live_preview()
            dlg.lift()
            dlg.focus_set()
            return
        self._preview_dialog = LivePreviewDialog(self)
        self.update_live_preview()
        self._preview_dialog.fit()

    def update_live_preview(self) -> None:
        """Redraw the Live Preview from the XML Editor text (only while its window is open)."""
        dlg = self._preview_dialog
        if dlg is None or not dlg.winfo_exists():
            return
        host = self._office_host()
        ribbon = build_ribbon_preview(self.xml_pane.get_text(), host=host)
        dlg.pane.update_preview(
            ribbon, self.custom_icons, host_label={"excel": "Excel", "word": "Word",
                                                   "powerpoint": "PowerPoint"}[host]
        )

    def _office_host(self) -> str:
        """Office host of the open document (structure-first, extension fallback; 'excel' when none)."""
        if self.work_copy is None:
            return "excel"
        if self._detected_host in ("excel", "word", "powerpoint"):
            return self._detected_host
        detected = detect_office_host(self.work_copy.path)
        if detected in ("excel", "word", "powerpoint"):
            self._detected_host = detected
            return detected
        ext = os.path.splitext(self.work_copy.source_path)[1].lower()
        if ext.startswith((".doc", ".dot")):
            return "word"
        if ext.startswith((".ppt", ".pot", ".ppa", ".pps")):
            return "powerpoint"
        return "excel"

    def select_node_by_key(self, tag: str, key: str) -> None:
        """Select the tree node a Live Preview element stands for (matched by id / idQ / idMso)."""
        node = next(
            (
                n
                for n in self._node_map.values()
                if key in (n.node_id, n.attributes.get("idQ"), n.attributes.get("idMso"))
            ),
            None,
        )
        if node is None:
            self.set_message(
                f"<{tag}> '{key}' is not in the Visual Tree",
                level="warning",
                detail="The XML Editor has edits not synced yet - click 'Sync to Visual'.",
            )
            return
        self.select_node_in_tree(node)

    def highlight_xml_for_node(self, node: RibbonNode) -> None:
        self.xml_pane.highlight_node(node, ensure_synced_cb=self.sync_model_to_code)

    def highlight_xml_for_preserved(self, block_name: str) -> None:
        line_num = self.xml_pane.highlight_preserved(
            block_name, ensure_synced_cb=self.sync_model_to_code
        )
        if line_num:
            self.set_message(
                f"Selected Preserved Block: <{block_name}> → Line {line_num} in XML Editor",
                level="idle",
            )

    # =========================================================================
    # TREEVIEW HOVER, SELECTION & CONTEXT MENU
    # =========================================================================
    def _on_tree_yscroll(self, first, last) -> None:
        self.tree_scroll.set(first, last)
        if hasattr(self, "tree_gutter"):
            self.tree_gutter.schedule_redraw()

    def _clear_tree_hover(self, redraw_gutter: bool = True) -> None:
        hovered = self._hovered_tree_item
        if hovered:
            if self.tree.exists(hovered):
                tags = list(self.tree.item(hovered, "tags"))
                if "row_hover" in tags:
                    tags.remove("row_hover")
                    self.tree.item(hovered, tags=tags)
            self._hovered_tree_item = None
        if redraw_gutter and hasattr(self, "tree_gutter"):
            self.tree_gutter.schedule_redraw()

    def _apply_row_hover(self, item_id: str, redraw_gutter: bool = True) -> bool:
        """Synchronize hovered row highlighting and `⋯` visibility across tree and gutter."""
        changed = False
        if item_id != self._pointer_row:
            self._pointer_row = item_id
            self._update_action_glyphs(redraw=False)
            changed = True

        if not item_id:
            if self._hovered_tree_item is not None:
                self._clear_tree_hover(redraw_gutter=False)
                changed = True
        elif self._hovered_tree_item != item_id:
            self._clear_tree_hover(redraw_gutter=False)
            if item_id not in self.tree.selection():
                tags = list(self.tree.item(item_id, "tags"))
                if "row_hover" not in tags:
                    tags.append("row_hover")
                    self.tree.item(item_id, tags=tags)
                self._hovered_tree_item = item_id
            changed = True

        if changed and redraw_gutter and hasattr(self, "tree_gutter"):
            self.tree_gutter.schedule_redraw()
        return changed

    def _update_row_tooltip_for(self, item_id: str, over_actions: bool = False) -> None:
        if not item_id:
            self._update_tree_tooltip(None)
            return
        node = self._node_map.get(item_id)
        if over_actions and self._row_has_menu(item_id):
            self._update_tree_tooltip((item_id, "actions"), lambda: _ACTIONS_TOOLTIP)
        elif item_id == self._file_row_id:
            self._update_tree_tooltip((item_id, "file"), self._get_document_status_tooltip)
        elif item_id == self._doc_row_id:
            self._update_tree_tooltip(
                (item_id, "document"),
                lambda: (
                    f"<customUI> ({self._xml_part_label or 'customUI14.xml'})\n"
                    "Select to edit Schema & onLoad VBA callback · Right-click for actions"
                ),
            )
        elif node:
            self._update_tree_tooltip((item_id, "row"), node.tooltip_summary)
        else:
            self._update_tree_tooltip(None)

    def _on_tree_motion(self, event) -> None:
        item_id = self.tree.identify_row(event.y)
        if hasattr(self, "tree_gutter"):
            self.tree_gutter.clear_hover()
        dots_iid = self._row_actions_hit(event.x, event.y)
        self._set_hovered_dots_item(dots_iid)
        self._apply_row_hover(item_id)
        if item_id != self._tip_suppressed_row:
            self._tip_suppressed_row = ""  # suppression lasts until the pointer leaves that row
        self._update_row_tooltip_for(item_id, over_actions=bool(dots_iid))

    def _update_tree_tooltip(self, key: tuple[str, str] | None, text_fn=None) -> None:
        """
        Tree tooltips appear only after the pointer RESTS on a row (500 ms), stay put while it
        moves within that row, and follow quickly (150 ms) when moving on from a visible one.
        """
        if key is not None and key[0] == self._tip_suppressed_row:
            key = None
        if key == self._tip_key:
            return  # same row/cell: keep the pending timer or the visible card untouched
        tip = self.hover_tooltip
        if tip.tip_window is not None:
            self._tip_last_visible_at = time.monotonic()
        warm = time.monotonic() - self._tip_last_visible_at < _TREE_TIP_WARM_S
        tip.hide()
        self._tip_key = key
        if key is not None:
            tip.schedule(text_fn, delay_ms=_TREE_TIP_FOLLOW_MS if warm else _TREE_TIP_DELAY_MS)

    def _suppress_tree_tooltip(self, event=None) -> None:
        """Click / scroll / key / menu: hide now and stay quiet until the pointer leaves the row."""
        if self.hover_tooltip.tip_window is not None:
            self._tip_last_visible_at = 0.0
        self.hover_tooltip.hide()
        self._tip_key = None
        y = getattr(event, "y", None)
        self._tip_suppressed_row = self.tree.identify_row(y) if y is not None else self._pointer_row

    def _pointer_widget(self):
        try:
            return self.winfo_containing(*self.winfo_pointerxy())
        except (tk.TclError, KeyError):
            return None

    def _on_tree_leave(self, event=None) -> None:
        pw = self._pointer_widget()
        gutter = getattr(self, "tree_gutter", None)
        if pw is self.tree or (gutter is not None and pw is gutter):
            return  # pointer moved between the tree and its left gutter
        if gutter is not None:
            gutter.clear_hover()
        self._set_hovered_dots_item("")
        self._clear_tree_hover(redraw_gutter=False)
        self._update_tree_tooltip(None)
        self._tip_suppressed_row = ""
        self._pointer_row = ""
        self._update_action_glyphs()

    # ---- Per-row ⋯ action button (same menu as right-click) -------------------------
    def _row_has_menu(self, item_id: str) -> bool:
        return bool(item_id) and self.tree.exists(item_id) and "hint" not in self.tree.item(
            item_id, "tags"
        )

    def _row_actions_bbox(self, item_id: str) -> tuple[int, int, int, int] | tuple[()]:
        """Return `(x, y, w, h)` of the per-row `⋯` box inside `self.tree`, or `()`."""
        if not self._row_has_menu(item_id):
            return ()
        row_box = self.tree.bbox(item_id)
        if not row_box:
            return ()
        rx, ry, rw, rh = row_box
        dots_w = getattr(self, "_row_dots_w", 0)
        if dots_w <= 0:
            return ()
        mid_y = ry + rh // 2
        img_left = -1
        for px in range(max(0, rx), rx + rw):
            if self.tree.identify_element(px, mid_y) == "image":
                img_left = px
                break
        if img_left < 0:
            return ()
        return (img_left, ry, dots_w, rh)

    def _row_actions_hit(self, x: int, y: int) -> str:
        """Return `item_id` if `(x, y)` inside `self.tree` hits its `⋯` sprite slice."""
        item_id = self.tree.identify_row(y)
        if not self._row_has_menu(item_id):
            return ""
        if self.tree.identify_element(x, y) != "image":
            return ""
        bbox = self._row_actions_bbox(item_id)
        if not bbox:
            return ""
        bx, _by, bw, _bh = bbox
        return item_id if bx <= x < bx + bw else ""

    def _set_hovered_dots_item(self, item_id: str) -> None:
        """Swap the hovered row's composite icon between normal and hover `⋯` states."""
        if item_id and not self._row_has_menu(item_id):
            item_id = ""
        prev = getattr(self, "_hovered_dots_item", "")
        if prev == item_id:
            return
        self._hovered_dots_item = item_id
        for iid, hovered in ((prev, False), (item_id, True)):
            if not iid or not self.tree.exists(iid):
                continue
            ico_key = getattr(self, "_item_icon_key", {}).get(iid)
            if not ico_key:
                continue
            palette = self._tree_row_hover_icons if hovered else self._tree_row_icons
            ico = palette.get(ico_key)
            if ico is not None:
                self.tree.item(iid, image=ico)
        self.tree.configure(cursor="hand2" if item_id else "arrow")

    def _update_action_glyphs(self, redraw: bool = True) -> None:
        """Track hovered/selected menu-eligible rows and refresh the left toggle gutter."""
        wanted = {self._pointer_row, *self.tree.selection()}
        wanted = {i for i in wanted if self._row_has_menu(i)}
        if wanted != self._action_rows:
            self._action_rows = wanted
        if redraw and hasattr(self, "tree_gutter"):
            self.tree_gutter.schedule_redraw()

    def _open_row_menu(self, item_id: str, x_root: int | None = None, y_root: int | None = None) -> None:
        """Open the menu for `item_id` (below its per-row `⋯` button when no position is given)."""
        dots_box = self._row_actions_bbox(item_id)
        row_box = self.tree.bbox(item_id)
        if not dots_box and not row_box and (x_root is None or y_root is None):
            return
        anchor = dots_box or row_box
        if x_root is None or y_root is None:
            x_root = self.tree.winfo_rootx() + (anchor[0] if anchor else 0)
            y_root = self.tree.winfo_rooty() + ((anchor[1] + anchor[3]) if anchor else 0)

        menu_y = (anchor[1] + 1) if anchor else 1
        show_tree_context_menu(
            self, types.SimpleNamespace(y=menu_y, x_root=x_root, y_root=y_root)
        )

    def _on_tree_click(self, event):
        self._drag_source_item = ""
        self._drag_active = False
        self._drag_start_y = event.y
        item_id = self.tree.identify_row(event.y)
        if not item_id or item_id == self._hint_item:
            return None

        dots_iid = self._row_actions_hit(event.x, event.y)
        if dots_iid:
            self._open_row_menu(dots_iid)
            return "break"

        if item_id in self._node_map:
            self._drag_source_item = item_id
        return None

    def _on_tree_drag_motion(self, event) -> None:
        if not self._drag_source_item or not self.tree.exists(self._drag_source_item):
            return
        if abs(event.y - self._drag_start_y) >= 6:
            self._drag_active = True

    def _on_tree_drag_release(self, event) -> None:
        src_id = self._drag_source_item
        was_dragging = self._drag_active
        self._drag_source_item = ""
        self._drag_active = False
        if not was_dragging or not src_id or not self.tree.exists(src_id):
            return
        target_id = self.tree.identify_row(event.y)
        if not target_id or target_id == src_id:
            return
        src_node = self._node_map.get(src_id)
        dst_node = self._node_map.get(target_id)
        if (
            src_node is None
            or dst_node is None
            or src_node.parent is None
            or src_node.parent is not dst_node.parent
        ):
            return
        siblings = src_node.parent.children
        if src_node not in siblings or dst_node not in siblings:
            return
        self._push_tree_undo(f"Move {src_node.display_text()}")
        src_idx = siblings.index(src_node)
        dst_idx = siblings.index(dst_node)
        siblings.insert(dst_idx, siblings.pop(src_idx))
        self.selected_node = src_node
        self.refresh_tree_view()
        self.sync_model_to_code()
        self.set_message(f"Reordered '{src_node.display_text()}'.", level="idle")

    def _on_tree_menu_key(self, _event=None):
        sel = self.tree.selection()
        item_id = sel[0] if sel else ""
        if item_id and self._row_has_menu(item_id):
            self.tree.see(item_id)
            self.tree.update_idletasks()
            self._open_row_menu(item_id)
        else:
            self.open_document_menu()
        return "break"

    def _on_tree_double_click(self, event):
        self._clear_tree_hover()
        item_id = self.tree.identify_row(event.y)
        if not item_id or item_id == self._hint_item:
            return
        # Double-click only jumps from a preserved block to its XML; renaming is done from the
        # row menu (right-click / ⋯) or F2, so an accidental double-click never opens a prompt.
        if "preserved" in self.tree.item(item_id, "tags"):
            block = _preserved_block_from_label(self.tree.item(item_id, "text"))
            if block:
                self.highlight_xml_for_preserved(block)
        if hasattr(self, "tree_gutter"):
            self.tree_gutter.schedule_redraw()

    def _refresh_properties_inspector(self, force: bool = False) -> None:
        if hasattr(self, "properties_inspector"):
            self.properties_inspector.refresh(force=force)

    def _on_tree_select(self, event=None) -> None:
        self._clear_tree_hover()
        self._update_action_glyphs()
        sel = self.tree.selection()
        if not sel:
            self.selected_node = None
            if hasattr(self, "properties_inspector"):
                self.properties_inspector.flush_pending_edits()
                self.properties_inspector.clear_selection()
            else:
                self._refresh_properties_inspector()
            return
        item_id = sel[0]
        next_node = self._node_map.get(item_id)
        item_tags = self.tree.item(item_id, "tags")
        item_text = self.tree.item(item_id, "text")
        # Update `selected_node` before flushing so any FocusOut refresh preserves the new row.
        self.selected_node = next_node
        if hasattr(self, "properties_inspector"):
            self.properties_inspector.flush_pending_edits()
        if "file" in item_tags:
            if hasattr(self, "properties_inspector"):
                self.properties_inspector.set_file_selected(True)
            return

        if "preserved" in item_tags:
            block = _preserved_block_from_label(item_text)
            if block:
                self.highlight_xml_for_preserved(block)
            if hasattr(self, "properties_inspector"):
                self.properties_inspector.set_preserved_block(block or "preserved")
            return

        if next_node:
            self.highlight_xml_for_node(next_node)
            self._refresh_properties_inspector()
        elif "document" in item_tags and hasattr(self, "properties_inspector"):
            self.properties_inspector.set_document_selected(True)
        elif hasattr(self, "properties_inspector"):
            self.properties_inspector.clear_selection()
        else:
            self._refresh_properties_inspector()

    def select_node_in_tree(self, node: RibbonNode) -> None:
        self._clear_tree_hover()
        item_id = self._item_map.get(node)
        if item_id:
            self.tree.selection_set(item_id)
            self.tree.see(item_id)
            self.selected_node = node
            self.highlight_xml_for_node(node)
            self._refresh_properties_inspector()

    def on_ctx_jump_to_xml(self) -> None:
        if self.selected_node:
            self.highlight_xml_for_node(self.selected_node)

    def _on_tree_right_click(self, event) -> None:
        show_tree_context_menu(self, event)

    # =========================================================================
    # TREE UNDO / REDO & NODE DUPLICATE / COPY / PASTE
    # =========================================================================
    def _snapshot_model_xml(self) -> str:
        return model_to_xml(self.ribbon_model, namespace=self._xml_namespace)

    def _push_tree_undo(self, label: str = "Edit") -> None:
        try:
            snap_xml = self._snapshot_model_xml()
        except Exception:
            return
        sel_id = self.selected_node.node_id if self.selected_node else ""
        if self._tree_undo_stack and self._tree_undo_stack[-1][0] == snap_xml:
            return
        self._tree_undo_stack.append((snap_xml, sel_id, label))
        if len(self._tree_undo_stack) > 40:
            self._tree_undo_stack.pop(0)
        self._tree_redo_stack.clear()

    def on_tree_undo(self) -> bool:
        if not self._tree_undo_stack:
            self.set_message("Nothing to undo in Visual Tree.", level="idle")
            return False
        cur_xml = self._snapshot_model_xml()
        cur_sel = self.selected_node.node_id if self.selected_node else ""
        prev_xml, prev_sel, label = self._tree_undo_stack.pop()
        self._tree_redo_stack.append((cur_xml, cur_sel, label))
        new_model, errors = xml_to_model(prev_xml)
        if errors:
            return False
        self._set_xml_schema_version(self._detect_xml_schema_version(prev_xml))
        self.ribbon_model = new_model
        self._synced_xml_text = prev_xml.strip()
        self.xml_pane.set_text(prev_xml)
        self.selected_node = None
        self.refresh_tree_view()
        if prev_sel:
            target = next((n for n in self._node_map.values() if n.node_id == prev_sel), None)
            if target:
                self.select_node_in_tree(target)
        self.update_live_preview()
        self._refresh_document_status()
        self.set_message(f"Undid: {label}", level="idle")
        return True

    def on_tree_redo(self) -> bool:
        if not self._tree_redo_stack:
            self.set_message("Nothing to redo in Visual Tree.", level="idle")
            return False
        cur_xml = self._snapshot_model_xml()
        cur_sel = self.selected_node.node_id if self.selected_node else ""
        next_xml, next_sel, label = self._tree_redo_stack.pop()
        self._tree_undo_stack.append((cur_xml, cur_sel, label))
        new_model, errors = xml_to_model(next_xml)
        if errors:
            return False
        self._set_xml_schema_version(self._detect_xml_schema_version(next_xml))
        self.ribbon_model = new_model
        self._synced_xml_text = next_xml.strip()
        self.xml_pane.set_text(next_xml)
        self.selected_node = None
        self.refresh_tree_view()
        if next_sel:
            target = next((n for n in self._node_map.values() if n.node_id == next_sel), None)
            if target:
                self.select_node_in_tree(target)
        self.update_live_preview()
        self._refresh_document_status()
        self.set_message(f"Redid: {label}", level="idle")
        return True

    def on_copy_node(self) -> bool:
        node = self._resolve_selected_node()
        if not node or not node.parent:
            self.set_message("Select a node in the Explorer tree to copy.", level="warning")
            return False
        cloned = node.clone(set())
        self._clipboard_node = cloned
        self.set_message(f"Copied {node_title(node.node_type)} '{node.display_text()}'.", level="idle")
        return True

    def on_paste_node(self) -> RibbonNode | None:
        src = self._clipboard_node
        if src is None:
            self.set_message("Clipboard has no copied Ribbon node.", level="warning")
            return None
        used_ids = self._collect_node_ids()
        cloned = src.clone(used_ids)
        if cloned.node_type == "tab":
            parent = self.ribbon_model
            after = self._selected_ancestor("tab")
            idx = (
                parent.children.index(after) + 1
                if after and after in parent.children
                else None
            )
        elif cloned.node_type == "group":
            parent = self._get_target_tab()
            if not parent:
                self.set_message("Select a Tab before pasting a Group.", level="warning")
                return None
            after = self._selected_ancestor("group")
            idx = (
                parent.children.index(after) + 1
                if after and after in parent.children
                else None
            )
        else:
            parent = self._get_target_group()
            if not parent:
                self.set_message("Select a Group before pasting a control.", level="warning")
                return None
            sel = self._resolve_selected_node()
            idx = (
                parent.children.index(sel) + 1
                if sel and sel in parent.children
                else None
            )
        self._push_tree_undo(f"Paste {node_title(cloned.node_type)}")
        parent.add_child(cloned, index=idx)
        self._added(cloned)
        return cloned

    def on_duplicate_node(self) -> RibbonNode | None:
        node = self._resolve_selected_node()
        if not node or not node.parent:
            self.set_message("Select a node in the Explorer tree to duplicate.", level="warning")
            return None
        if node.node_type == "tab" and "idMso" in node.attributes:
            self.set_message("Built-in tabs cannot be duplicated.", level="warning")
            return None
        self._push_tree_undo(f"Duplicate {node_title(node.node_type)}")
        used_ids = self._collect_node_ids()
        cloned = node.clone(used_ids)
        if cloned.label and not cloned.label.endswith(" (Copy)"):
            cloned.label = f"{cloned.label} (Copy)"
        parent = node.parent
        idx = parent.children.index(node) + 1 if node in parent.children else None
        parent.add_child(cloned, index=idx)
        self._added(cloned)
        return cloned

    # =========================================================================
    # CONTEXT MENU ACTIONS
    # =========================================================================
    def _resolve_selected_node(self) -> RibbonNode | None:
        if not self.selected_node:
            sel = self.tree.selection()
            if sel:
                self.selected_node = self._node_map.get(sel[0])
        return self.selected_node

    def apply_node_label(self, node: RibbonNode, new_val: str, *, allow_empty: bool = True) -> bool:
        """Update `node.label` from Inspector or Rename dialog, keeping XML ID untouched."""
        if not node or not node.parent:
            return False
        if node.node_type == "tab" and "idMso" in node.attributes:
            self.set_message(
                "A built-in tab keeps Office's own label - it cannot be renamed.", level="warning"
            )
            return False
        cleaned = new_val.strip()
        if not cleaned and not allow_empty:
            return False
        if cleaned == node.label:
            return True
        old_label = node.label
        self._push_tree_undo(f"Rename '{old_label or node.node_id}'")
        node.label = cleaned
        self.refresh_tree_view()
        self.sync_model_to_code()
        old_core = id_core_from_label(old_label)
        id_from_old_label = bool(old_core) and node.node_id.startswith(
            ID_PREFIXES.get(node.node_type, f"{node.node_type}_") + old_core
        )
        if cleaned and id_from_old_label and id_core_from_label(cleaned) != old_core:
            self.set_message(
                f"Renamed to: '{cleaned}' - XML ID is still '{node.node_id}'",
                level="warning",
                detail="The XML ID does not follow the label. Edit XML ID in Properties "
                "Inspector to rename it (update any VBA that checks control.Id).",
            )
        else:
            self.set_message(
                f"Renamed to: '{cleaned}'" if cleaned else f"Cleared label on '{node.node_id}'",
                level="success" if cleaned else "idle",
            )
        return True

    def on_ctx_rename(self) -> None:
        node = self._resolve_selected_node()
        if not node or not node.parent:
            messagebox.showwarning(
                "Notice", "Please select an element in the tree to rename.", parent=self
            )
            return
        if node.node_type == "tab" and "idMso" in node.attributes:
            self.set_message(
                "A built-in tab keeps Office's own label - it cannot be renamed.", level="warning"
            )
            return
        new_val = prompt_text_dialog(
            self, "Rename Label", f"{node_title(node.node_type)} Label:", node.label or node.node_id
        )
        if new_val:
            self.apply_node_label(node, new_val, allow_empty=False)

    def apply_node_id(self, node: RibbonNode, new_id: str) -> bool:
        """Validate and assign a unique `id` to `node`."""
        if not node:
            return False
        locked_attr = next((a for a in ("idMso", "idQ") if a in node.attributes), None)
        if locked_attr:
            messagebox.showwarning(
                "Built-in Control",
                f"'{node.display_text()}' is identified by "
                f"{locked_attr}=\"{node.attributes[locked_attr]}\", "
                "so its XML ID cannot be changed here.",
                parent=self,
            )
            return False
        old_id = node.node_id
        cleaned_id = safe_xml_id(new_id)
        if not cleaned_id or cleaned_id == old_id:
            return cleaned_id == old_id
        if cleaned_id in self._collect_node_ids() - {old_id}:
            messagebox.showwarning(
                "XML ID Already Used",
                f"'{cleaned_id}' is already the ID of another element.\n"
                "Every XML ID must be unique.",
                parent=self,
            )
            return False
        snap = self._get_cached_vba_snapshot_for_active_file()
        modules = [m.name for m in snap.modules if f'"{old_id}"' in m.source_code] if snap else []
        if modules and not messagebox.askyesno(
            "XML ID Used in VBA",
            f"'{old_id}' appears in VBA module(s): {', '.join(modules)}\n"
            f"(e.g. If control.Id = \"{old_id}\").\n\n"
            f"Change it to '{cleaned_id}' anyway? The VBA code is not updated.",
            icon="warning",
            parent=self,
        ):
            return False
        self._push_tree_undo(f"Change ID '{old_id}'")
        node.node_id = cleaned_id
        self.refresh_tree_view()
        self.sync_model_to_code()
        self.set_message(f"Updated XML ID to: '{cleaned_id}'", level="success")
        return True

    def on_ctx_change_id(self) -> None:
        if not self.selected_node:
            return
        locked_attr = next(
            (a for a in ("idMso", "idQ") if a in self.selected_node.attributes), None
        )
        if locked_attr:
            messagebox.showwarning(
                "Built-in Control",
                f"'{self.selected_node.display_text()}' is identified by "
                f"{locked_attr}=\"{self.selected_node.attributes[locked_attr]}\", "
                "so its XML ID cannot be changed here.",
                parent=self,
            )
            return
        new_id = prompt_text_dialog(
            self,
            "Change XML ID",
            f"{node_title(self.selected_node.node_type)} XML ID (unique):",
            self.selected_node.node_id,
        )
        if new_id:
            self.apply_node_id(self.selected_node, new_id)

    def _on_vba_snapshot_updated(self, snapshot: VbaProjectSnapshot, announce: bool = True) -> None:
        self._vba_scan_error = None
        self.vba_snapshot = snapshot
        self._refresh_macro_manager()
        self.refresh_tree_view()
        if announce:
            text, level, detail = self._format_vba_snapshot_message(snapshot)
            self.set_message(text, level=level, detail=detail)

    def _get_cached_vba_snapshot_for_active_file(self) -> VbaProjectSnapshot | None:
        snap = self.vba_snapshot
        if snap is None:
            return None
        active_path = self._active_work_path()
        if not active_path:
            return snap
        try:
            if os.path.normcase(os.path.abspath(snap.file_path)) != os.path.normcase(
                os.path.abspath(active_path)
            ):
                return None
        except Exception:
            return None
        return snap

    def scan_vba_macros_async(self, show_errors: bool = True) -> None:
        if self._vba_scanning:
            return

        target_path = self._active_work_path()
        if not target_path:
            if show_errors:
                messagebox.showwarning(
                    "No Office File",
                    "Please browse or load a macro-enabled Office file (.xlsm, .docm, .pptm) first.",
                )
            return
        if not self._ensure_work_copy_fresh():
            return

        self._vba_scanning = True
        self._vba_scan_error = None
        self._refresh_macro_manager()
        self.set_message(
            f"Reading VBA project via Office COM: {os.path.basename(self.work_copy.source_path)}...",
            level="active",
        )

        run_vba_scan_async(
            self,
            target_path,
            read_vba_project_com,
            on_success=self._handle_vba_scan_success,
            on_error=lambda e: self._handle_vba_scan_error(e, show_errors),
        )

    def _handle_vba_scan_success(self, snapshot: VbaProjectSnapshot) -> None:
        self._vba_scanning = False
        self._on_vba_snapshot_updated(snapshot, announce=True)

    def _handle_vba_scan_error(self, exc: Exception, show_errors: bool = True) -> None:
        self._vba_scanning = False
        if isinstance(exc, VbaTrustAccessError):
            self._vba_scan_error = "Trust Blocked"
        elif isinstance(exc, VbaProtectedError):
            self._vba_scan_error = "Locked"
        elif isinstance(exc, UnsupportedOfficeFormatError):
            self._vba_scan_error = "Macro-free File"
        elif isinstance(exc, FileNotFoundError):
            self._vba_scan_error = "File Missing"
        else:
            self._vba_scan_error = type(exc).__name__
        self._refresh_macro_manager()
        self.set_message(
            f"VBA COM Error: {self._vba_scan_error}",
            level="error",
            detail=f"Office COM scan failed ({type(exc).__name__}): {str(exc)}",
        )
        if show_errors:
            show_vba_scan_error(self, exc)

    def apply_node_macro(self, node: RibbonNode, new_macro: str) -> bool:
        """Validate and update `onAction` / `onChange` on `node`."""
        cleaned = new_macro.strip()
        if cleaned and not RE_MACRO_VALID.match(cleaned):
            messagebox.showwarning(
                "Invalid Macro Name",
                f"'{cleaned}' is not a valid VBA macro identifier.\n\n"
                "Use a valid VBA Sub name (e.g. RunReport or Module1.RunReport).",
                parent=self,
            )
            return False
        self.assign_macro(node, cleaned)
        return True

    def assign_macro(self, node: RibbonNode, new_macro: str) -> None:
        """Set (or clear, when blank) the onAction / onChange macro of `node`."""
        self._push_tree_undo(f"Assign macro on '{node.display_text()}'")
        attr_key = macro_attr_key(node.node_type)
        cleaned = new_macro.strip()
        if not cleaned:
            node.attributes.pop(attr_key, None)
            self.sync_model_to_code()
            self.set_message(f"Cleared {attr_key} macro callback", level="idle")
            return
        node.attributes[attr_key] = cleaned
        self.sync_model_to_code()
        self.set_message(f"Updated {attr_key} macro to: '{cleaned}'", level="success")

    # =========================================================================
    # VBA CALLBACK GENERATION (dynamic callbacks, onLoad, full module)
    # =========================================================================
    def apply_node_dynamic_callback(
        self,
        node: RibbonNode,
        attr_name: str,
        new_val: str,
        *,
        show_stub: bool = False,
    ) -> bool:
        """Set or clear a dynamic callback attribute (`getEnabled`, `getVisible`, etc.) on `node`."""
        cleaned = new_val.strip()
        if cleaned and not RE_MACRO_VALID.match(cleaned):
            messagebox.showwarning(
                "Invalid Macro Name",
                f"'{cleaned}' is not a valid VBA callback identifier.\n\n"
                "Use a valid VBA Sub name (e.g. Get_BtnRun_Enabled or Module1.Get_BtnRun_Enabled).",
                parent=self,
            )
            return False
        self._push_tree_undo(f"Set {attr_name} on '{node.display_text()}'")
        if not cleaned:
            node.attributes.pop(attr_name, None)
            self.refresh_tree_view()
            self.sync_model_to_code()
            self.set_message(f"Cleared {attr_name} callback.", level="idle")
            return True
        node.attributes[attr_name] = cleaned
        self.refresh_tree_view()
        self.sync_model_to_code()
        self.set_message(f"Set {attr_name}='{cleaned}'", level="success")
        if show_stub:
            stub = generate_dynamic_callback_stub(
                attr_name, cleaned, node.label or node.node_id
            )
            show_vba_stub_dialog(
                self,
                stub,
                node_label=f"{node.display_text()} ({attr_name})",
            )
        return True

    def apply_onload_callback(self, new_val: str, *, show_stub: bool = False) -> bool:
        """Set or clear `<customUI onLoad="...">` on the root Ribbon model."""
        cleaned = new_val.strip()
        if cleaned and not RE_MACRO_VALID.match(cleaned):
            messagebox.showwarning(
                "Invalid Macro Name",
                f"'{cleaned}' is not a valid VBA callback identifier.\n\n"
                "Use a valid VBA Sub name (e.g. Ribbon_OnLoad or Module1.Ribbon_OnLoad).",
                parent=self,
            )
            return False
        self._push_tree_undo("Set customUI onLoad")
        if not cleaned:
            self.ribbon_model.attributes.pop("onLoad", None)
            self.sync_model_to_code()
            self.set_message("Cleared customUI onLoad callback.", level="idle")
            return True
        self.ribbon_model.attributes["onLoad"] = cleaned
        self.sync_model_to_code()
        self.set_message(f"Set customUI onLoad='{cleaned}'", level="success")
        if show_stub:
            stub = generate_dynamic_callback_stub("onLoad", cleaned, "customUI")
            show_vba_stub_dialog(
                self,
                stub,
                node_label=f"customUI (onLoad={cleaned})",
            )
        return True

    # =========================================================================
    # MACRO MANAGER (non-modal window: control -> Sub, VBA code, signature update)
    # =========================================================================
    def open_macro_manager(self, node: RibbonNode | None = None) -> None:
        """Show the Macro Manager (one window), with `node` selected when given."""
        from .macro_manager import MacroManagerDialog
        dlg = self._macro_manager
        if dlg is not None and dlg.winfo_exists():
            dlg.select_control(node)
        else:
            self._macro_manager = MacroManagerDialog(self, node=node)
        # First open of a document: read its VBA so the Sub list is ready.
        if (
            self.work_copy is not None
            and not self._vba_scanning
            and self._vba_scan_error is None
            and self._get_cached_vba_snapshot_for_active_file() is None
        ):
            self.scan_vba_macros_async()

    def confirm_clear_macro(self, node: RibbonNode, parent=None) -> bool:
        """Ask before removing the macro of `node` (shared by the row menu and Macro Manager)."""
        attr_key = macro_attr_key(node.node_type)
        cur_macro = node.attributes.get(attr_key, "").strip()
        if not cur_macro:
            return False
        return messagebox.askyesno(
            "Clear Macro",
            f"Remove the macro '{cur_macro}' from '{node.label or node.node_id}'?\n\n"
            f"Control ID: {node.node_id}\n"
            f"Attribute: {attr_key}\n\n"
            "The VBA Sub itself is not deleted.",
            icon="warning",
            default="no",
            parent=parent or self,
        )

    def on_macro_manager_rescan(self) -> None:
        """Rescan from the Macro Manager; without an open document, pick one first."""
        if not self._active_work_path():
            picked = filedialog.askopenfilename(
                parent=self._macro_manager or self,
                title="Select Macro-Enabled Office File to Scan VBA",
                filetypes=[
                    (
                        "Macro-Enabled Office Files (*.xlsm, *.xlam, *.docm, *.pptm)",
                        "*.xlsm *.xlam *.xltm *.docm *.dotm *.pptm *.ppam *.potm",
                    ),
                    ("All Files (*.*)", "*.*"),
                ],
            )
            if not picked or not self._attach_document(picked):
                return
        self.scan_vba_macros_async()

    def _refresh_macro_manager(self) -> None:
        dlg = self._macro_manager
        if dlg is not None and dlg.winfo_exists():
            dlg.refresh()

    # =========================================================================
    # DOCUMENT LAYER: ORIGINAL (read once) -> HIDDEN WORKING COPY -> <stem>_CustomUI OUTPUT
    # =========================================================================
    def _attach_document(self, path: str) -> bool:
        """
        Make `path` the active original, create its hidden working copy and fix the output
        file (`<stem>_CustomUI<ext>`). The ribbon layer (memory) is left untouched;
        `load_office_file` loads it afterwards when wanted.
        """
        leftover = find_leftover_work_copy(path)
        is_same_doc = self.work_copy is not None and os.path.normcase(
            self.work_copy.source_path
        ) == os.path.normcase(os.path.abspath(path))
        reuse = False
        if leftover and not is_same_doc:
            answer = messagebox.askyesnocancel(
                "Recover Working Copy?",
                f"A working copy of '{os.path.basename(path)}' from a previous session was found.\n"
                "It may contain VBA edits that were never saved.\n\n"
                "Yes = continue with that working copy\n"
                "No = discard it and start fresh from the original",
                icon="warning",
                parent=self,
            )
            if answer is None:
                return False
            reuse = bool(answer)

        is_open, app_hint = check_file_open_by_other_app(path)
        if is_open:
            messagebox.showwarning(
                "File In Use Warning",
                f"The file '{os.path.basename(path)}' appears to be open in {app_hint}.\n\n"
                "Warning: Modifying or saving this file while it is open in another application "
                "may cause file lock errors or lose changes.\n\n"
                "Recommendation: Please close the file in the other application before saving.",
                parent=self,
            )
            self.set_message(
                f"Warning: '{os.path.basename(path)}' is open in {app_hint}.",
                level="warning",
            )
        elif office_doc_has_unsaved_changes(path):
            messagebox.showwarning(
                "Unsaved Changes in Office",
                f"'{os.path.basename(path)}' is open in Office with unsaved changes.\n\n"
                "The studio works on the last SAVED version. Save it in Office and open it "
                "again here to include those changes.",
                parent=self,
            )

        try:
            new_copy = create_work_copy(path, reuse_existing=reuse)
        except Exception as exc:
            self.set_message("Cannot create working copy.", level="error", detail=str(exc))
            messagebox.showerror("Error", f"Cannot create a working copy of the document:\n{exc}")
            return False

        if self.work_copy is not None and self.work_copy.path != new_copy.path:
            self.work_copy.discard()
        self.work_copy = new_copy
        self.output_path = default_output_path(new_copy.source_path)
        self._output_confirmed = True
        self._last_saved_at = ""
        self._session_backed_up = False
        self._vba_dirty = new_copy.recovered
        self.vba_snapshot = None
        self._vba_scan_error = None
        self._refresh_macro_manager()
        self._refresh_document_status()
        return True

    def _active_work_path(self) -> str:
        """Working-copy path of the opened document ('' when no document is open)."""
        if self.work_copy is None:
            return ""
        if not os.path.exists(self.work_copy.path):
            # Deleted from outside the studio: rebuild it from the original if still there.
            source = self.work_copy.source_path
            try:
                self.work_copy = create_work_copy(source)
            except OSError as exc:
                self.work_copy = None
                self._vba_dirty = False
                self._refresh_document_status()
                self.set_message(
                    "Document no longer available - please open it again.",
                    level="error",
                    detail=f"{source}\n{exc}",
                )
                return ""
            self._vba_dirty = False
        return self.work_copy.path

    def _ensure_work_copy_fresh(self) -> bool:
        """If the original changed on disk since it was opened, ask whether to reload it."""
        if self.work_copy is None or not self.work_copy.source_changed():
            return True
        answer = messagebox.askyesnocancel(
            "Original File Changed",
            f"'{os.path.basename(self.work_copy.source_path)}' was modified outside the studio.\n\n"
            "Yes = reload the working copy from it (VBA edits made here are lost)\n"
            "No = keep working on the current working copy",
            icon="warning",
            parent=self,
        )
        if answer is None:
            return False
        if answer:
            self.work_copy.refresh_from_source()
            self._vba_dirty = False
            self.vba_snapshot = None
            self._refresh_macro_manager()
        else:
            self.work_copy.acknowledge_source()
        self._refresh_document_status()
        return True

    def _on_vba_modified(self) -> None:
        self._vba_dirty = True
        self._refresh_document_status()

    def _icons_signature(self) -> tuple:
        return tuple(sorted((k, hash(v)) for k, v in self.custom_icons.items()))

    def _mark_saved_state(self, xml_text: str | None = None) -> None:
        """Remember what the output (or the freshly opened original) contains."""
        baseline = self.xml_pane.get_text().strip() if xml_text is None else xml_text.strip()
        self._saved_state = (baseline, self._icons_signature())
        self._refresh_document_status()

    def _unsaved_parts(self) -> list[str]:
        """Which layers differ from the last Save (or from the freshly opened original)."""
        if self.work_copy is None:
            return []
        parts = []
        if self.xml_pane.get_text().strip() != self._saved_state[0]:
            parts.append("Ribbon XML")
        if self._icons_signature() != self._saved_state[1]:
            parts.append("Custom icons")
        if self._vba_dirty:
            parts.append("VBA code")
        return parts

    def is_dirty(self) -> bool:
        return bool(self._unsaved_parts())

    def _xml_part_package_path(self) -> str:
        return CUSTOM_UI_07_PATH if self._xml_namespace == OFFICE_2007_NS else CUSTOM_UI_14_PATH

    def _detect_xml_schema_version(self, xml_text: str, xml_path: str | None = None) -> str:
        if OFFICE_2010_NS in xml_text:
            return OFFICE_2010_NS
        if OFFICE_2007_NS in xml_text or xml_path == CUSTOM_UI_07_PATH:
            return OFFICE_2007_NS
        return self._xml_namespace if not xml_text.strip() else OFFICE_2010_NS

    def _update_xml_name_label(self) -> None:
        if not hasattr(self, "tree"):
            return
        has_file = self.work_copy is not None
        has_file_row = bool(self._file_row_id and self.tree.exists(self._file_row_id))
        if has_file != has_file_row:
            self.refresh_tree_view()
            return
        if has_file_row:
            file_text = self._file_row_display_text()
            if self.tree.item(self._file_row_id, "text") != file_text:
                self.tree.item(self._file_row_id, text=file_text)
            file_icon_key = self._file_row_icon_key()
            if self._item_icon_key.get(self._file_row_id) != file_icon_key:
                self._item_icon_key[self._file_row_id] = file_icon_key
                hovered = self._hovered_dots_item == self._file_row_id
                palette = self._tree_row_hover_icons if hovered else self._tree_row_icons
                img = palette.get(file_icon_key) or self.tree_icons.get(file_icon_key, "")
                if img:
                    self.tree.item(self._file_row_id, image=img)
        if self._doc_row_id and self.tree.exists(self._doc_row_id):
            new_text = self._customui_row_display_text()
            if self.tree.item(self._doc_row_id, "text") != new_text:
                self.tree.item(self._doc_row_id, text=new_text)

    def _set_xml_schema_version(self, namespace: str) -> None:
        is_2007 = namespace == OFFICE_2007_NS
        self._xml_namespace = OFFICE_2007_NS if is_2007 else OFFICE_2010_NS
        self._xml_part_label = "customUI.xml" if is_2007 else "customUI14.xml"
        if hasattr(self, "_xml_version_var"):
            self._xml_version_var.set(self._xml_namespace)
        self._update_xml_name_label()

    def _confirm_schema_change(self, target_ns: str) -> bool:
        """Ask the user to confirm switching CustomUI schema version."""
        ns = OFFICE_2007_NS if target_ns == OFFICE_2007_NS else OFFICE_2010_NS
        if ns == self._xml_namespace:
            return True
        current_label = (
            "Office 2007 (customUI.xml)"
            if self._xml_namespace == OFFICE_2007_NS
            else "Office 2010+ (customUI14.xml)"
        )
        target_label = (
            "Office 2007 (customUI.xml)"
            if ns == OFFICE_2007_NS
            else "Office 2010+ (customUI14.xml)"
        )
        return bool(
            messagebox.askyesno(
                "Confirm CustomUI Schema Change",
                (
                    f"Change CustomUI schema from {current_label} to {target_label}?\n\n"
                    "The file defaults to its original CustomUI standard. Switching schema "
                    "changes the XML namespace and package part name, which may cause "
                    "compatibility issues or file corruption in Office."
                ),
                icon="warning",
                default="no",
                parent=self,
            )
        )

    def on_switch_xml_version(self, target_ns: str | None = None) -> bool:
        ns = target_ns or (
            self._xml_version_var.get() if hasattr(self, "_xml_version_var") else OFFICE_2010_NS
        )
        ns = OFFICE_2007_NS if ns == OFFICE_2007_NS else OFFICE_2010_NS
        if ns == self._xml_namespace:
            if hasattr(self, "_xml_version_var"):
                self._xml_version_var.set(self._xml_namespace)
            return True
        if not self._confirm_schema_change(ns):
            if hasattr(self, "_xml_version_var"):
                self._xml_version_var.set(self._xml_namespace)
            self.set_message("CustomUI schema change cancelled.", level="idle")
            return False
        self._set_xml_schema_version(ns)

        current_xml = self.xml_pane.get_text()
        if current_xml.strip():
            was_synced = current_xml.strip() == self._synced_xml_text
            other_ns = OFFICE_2010_NS if ns == OFFICE_2007_NS else OFFICE_2007_NS
            updated_xml = (
                current_xml.replace(other_ns, ns)
                if other_ns in current_xml
                else model_to_xml(self.ribbon_model, namespace=ns)
            )
            self._syncing_code = True
            try:
                self.xml_pane.set_text(updated_xml)
                self.xml_pane.set_error_lines(find_validation_error_lines(updated_xml))
                if was_synced:
                    self._synced_xml_text = updated_xml.strip()
                self.highlight_xml_syntax()
            finally:
                self._syncing_code = False

        self.update_live_preview()
        self._refresh_document_status()
        self._refresh_properties_inspector()
        label = "Office 2007 (customUI.xml)" if ns == OFFICE_2007_NS else "Office 2010+ (customUI14.xml)"
        self.set_message(f"Switched CustomUI version to {label}.", level="idle")
        return True

    def _file_row_display_text(self) -> str:
        return os.path.basename(self.output_path) if self.output_path else ""

    def _file_row_icon_key(self) -> str:
        """Icon key for the open document row based on its detected Office host."""
        return f"office_{self._office_host()}"

    def _customui_row_display_text(self) -> str:
        part = self._xml_part_label or "customUI14.xml"
        return f"<customUI> ({part})"

    def _update_empty_state(self) -> None:
        """Show a centered Empty State card inside `tree_card` when no document or design is active."""
        frame = getattr(self, "_empty_state_frame", None)
        if frame is None:
            return
        has_content = (
            self.work_copy is not None
            or bool(self.ribbon_model.children)
            or bool(self.ribbon_model.active_preserved_tags())
            or (hasattr(self, "xml_pane") and bool(self.xml_pane.get_text().strip()))
        )
        if has_content:
            frame.place_forget()
            return

        rec_frame = getattr(self, "_empty_recents_frame", None)
        if rec_frame is not None:
            for child in rec_frame.winfo_children():
                child.destroy()
            recents = get_recent_files(existing_only=True)[:3]
            if recents:
                tk.Label(
                    rec_frame,
                    text="Recent Files",
                    font=FONT_UI_BODY_BOLD,
                    bg=C_BG_CARD,
                    fg=C_TEXT_SECONDARY,
                    anchor="center",
                ).pack(fill="x", pady=(0, 3))
                for r_path in recents:
                    link = tk.Label(
                        rec_frame,
                        text=os.path.basename(r_path),
                        font=FONT_UI_BODY,
                        bg=C_BG_CARD,
                        fg=C_ACCENT,
                        cursor="hand2",
                        anchor="center",
                    )
                    link.pack(fill="x", pady=1)
                    link.bind("<Enter>", lambda _e, w=link: w.config(fg=C_ACCENT_HOVER))
                    link.bind("<Leave>", lambda _e, w=link: w.config(fg=C_ACCENT))
                    link.bind("<Button-1>", lambda _e, p=r_path: self._open_recent_file(p))
                    attach_tooltip(link, r_path)

        frame.place(relx=0.5, rely=0.45, anchor="center", relwidth=0.88)

    def _refresh_document_status(self) -> None:
        """Update window title, Open/Save/Close chip states, and the tree file/<customUI> labels."""
        self.title(f"{__app_name__} v{__version__}")
        has_doc = self.work_copy is not None
        if hasattr(self, "chip_tree_save"):
            self._set_header_chip_enabled(
                self.chip_tree_save, has_doc, accent=(has_doc and self.is_dirty())
            )
        if hasattr(self, "chip_tree_close"):
            self._set_header_chip_enabled(self.chip_tree_close, has_doc)
        self._update_tree_hint()
        self._update_xml_name_label()
        self._update_empty_state()

    def _get_document_status_tooltip(self) -> str:
        if self.work_copy is None:
            return ""
        lines = [
            os.path.basename(self.output_path),
            f"Path: {self.output_path}",
        ]
        parts = self._unsaved_parts()
        if parts:
            lines.append(f"Status: Unsaved ({', '.join(parts)})")
        elif self._last_saved_at:
            lines.append(f"Status: Saved (all changes saved at {self._last_saved_at})")
        else:
            lines.append("Status: Saved (no unsaved changes)")
        if self.work_copy.recovered:
            lines.append("Recovered working copy from a previous session")
        return "\n".join(lines)

    def _confirm_leave_document(self, action: str) -> bool:
        """Ask to Save / Don't Save / Cancel when unsaved work would be dropped by `action`."""
        if not self.is_dirty():
            return True
        answer = messagebox.askyesnocancel(
            "Save Changes?",
            f"Save changes to '{os.path.basename(self.output_path)}' before {action}?",
            parent=self,
        )
        if answer is None:
            return False
        return self.on_save() if answer else True

    def _is_vba_busy(self) -> bool:
        manager = self._macro_manager
        writing = manager is not None and manager.winfo_exists() and manager._writing_vba
        return bool(self._vba_scanning or writing)

    def _ensure_vba_idle(self, action_verb: str) -> bool:
        if self._is_vba_busy():
            self.set_message(
                f"Wait until the VBA read / update finishes, then {action_verb}.",
                level="warning",
            )
            return False
        return True

    def on_close_document(self) -> None:
        """Close the open document (asks to save first) and return to the empty workspace."""
        if self.work_copy is None:
            return
        if not self._ensure_vba_idle("close"):
            return
        if not self._confirm_leave_document("closing it"):
            return
        name = os.path.basename(self.work_copy.source_path)
        self.work_copy.discard()
        self.work_copy = None
        self.output_path = ""
        self._last_saved_at = ""
        self._session_backed_up = False
        self._set_xml_schema_version(OFFICE_2010_NS)
        self._vba_dirty = False
        self._detected_host = None
        self._detected_macro_enabled = None
        self.vba_snapshot = None
        self._vba_scan_error = None
        self._tree_undo_stack.clear()
        self._tree_redo_stack.clear()
        self.ribbon_model = RibbonNode("root", "customUI")
        self.selected_node = None
        if hasattr(self, "properties_inspector"):
            self.properties_inspector.clear_selection()
        self.custom_icons.clear()
        self.xml_pane.set_text("")
        self.xml_pane.set_error_lines({})
        self._synced_xml_text = ""
        self._xml_alert_active = False
        self.refresh_tree_view()
        self._refresh_macro_manager()
        self.update_live_preview()
        self._refresh_document_status()
        self.set_message(f"Closed: {name}", level="idle")

    def on_close_request(self) -> None:
        if not self._ensure_vba_idle("close the application"):
            return
        if self._confirm_leave_document("closing"):
            self.destroy()

    def destroy(self) -> None:
        for attr in ("_split_after_id", "_left_split_after_id", "_xml_check_after_id"):
            aid = getattr(self, attr, None)
            if aid is not None:
                try:
                    self.after_cancel(aid)
                except tk.TclError:
                    pass
                setattr(self, attr, None)
        if hasattr(self, "hover_tooltip"):
            self.hover_tooltip.hide()
        try:
            for jid in self.tk.splitlist(self.tk.call("after", "info")):
                try:
                    self.tk.call("after", "cancel", jid)
                except tk.TclError:
                    pass
        except tk.TclError:
            pass
        if self.work_copy is not None:
            self.work_copy.discard()
            self.work_copy = None
        super().destroy()

    def on_ctx_manage_items(self) -> None:
        target_node = self.selected_node
        if not target_node or target_node.node_type != "dropDown":
            return
        try:
            snap_before = self._snapshot_model_xml()
        except Exception:
            snap_before = ""
        sel_id = target_node.node_id
        undo_label = f"Edit items of '{target_node.display_text()}'"
        pushed_undo = False

        def _on_items_updated() -> None:
            nonlocal pushed_undo
            if not pushed_undo:
                if snap_before and (
                    not self._tree_undo_stack or self._tree_undo_stack[-1][0] != snap_before
                ):
                    self._tree_undo_stack.append((snap_before, sel_id, undo_label))
                    if len(self._tree_undo_stack) > 40:
                        self._tree_undo_stack.pop(0)
                    self._tree_redo_stack.clear()
                pushed_undo = True
            self.refresh_tree_view()
            self.sync_model_to_code()

        DropdownItemsDialog(
            self,
            target_node,
            on_update=_on_items_updated,
        )

    def apply_node_attr(
        self, node: RibbonNode, attr_name: str, new_val: str, *, refresh_tree: bool = False
    ) -> bool:
        """Update or clear a scalar attribute (`supertip`, `sizeString`, `size`, `showLabel`, `showImage`)."""
        if not node:
            return False
        cleaned = new_val.strip() if attr_name in ("supertip", "sizeString") else new_val
        cur = node.attributes.get(attr_name, "")
        if cleaned == cur:
            return True
        self._push_tree_undo(f"Set {attr_name} on '{node.display_text()}'")
        if not cleaned:
            node.attributes.pop(attr_name, None)
        else:
            node.attributes[attr_name] = cleaned
        if refresh_tree:
            self.refresh_tree_view()
        self.sync_model_to_code()
        self.set_message(
            f"Set {attr_name}='{cleaned}'" if cleaned else f"Cleared {attr_name}",
            level="idle",
        )
        return True

    def apply_node_icon_mso(self, node: RibbonNode, icon_name: str) -> bool:
        """Assign `imageMso` to `node` (clearing mutually exclusive `image`)."""
        if not node:
            return False
        cleaned = icon_name.strip()
        if not cleaned:
            return self.clear_node_icon(node)
        if " " in cleaned or any(ch in cleaned for ch in ('"', "'", "<", ">", "&")):
            messagebox.showwarning(
                "Invalid imageMso Name",
                "Office imageMso names cannot contain spaces or XML characters (<, >, &, quotes).",
                parent=self,
            )
            return False
        self._push_tree_undo(f"Set imageMso={cleaned}")
        node.attributes.pop("image", None)
        node.attributes["imageMso"] = cleaned
        self.sync_model_to_code()
        self.set_message(f"Assigned imageMso: {cleaned}", level="success")
        return True

    def apply_node_custom_image(self, node: RibbonNode, icon_id: str) -> bool:
        """Assign custom PNG `image` ID to `node` (clearing mutually exclusive `imageMso`)."""
        if not node:
            return False
        cleaned = icon_id.strip()
        if not cleaned:
            return self.clear_node_icon(node)
        if " " in cleaned or any(ch in cleaned for ch in ('"', "'", "<", ">", "&")):
            messagebox.showwarning(
                "Invalid Image ID",
                "Custom image IDs cannot contain spaces or XML characters (<, >, &, quotes).",
                parent=self,
            )
            return False
        self._push_tree_undo(f"Set image={cleaned}")
        node.attributes.pop("imageMso", None)
        node.attributes["image"] = cleaned
        self.sync_model_to_code()
        self.set_message(f"Assigned custom PNG icon: {cleaned}", level="success")
        return True

    def clear_node_icon(self, node: RibbonNode) -> bool:
        """Remove both `imageMso` and `image` from `node`."""
        if not node:
            return False
        if "imageMso" not in node.attributes and "image" not in node.attributes:
            return True
        self._push_tree_undo("Remove icon")
        node.attributes.pop("imageMso", None)
        node.attributes.pop("image", None)
        self.sync_model_to_code()
        self.set_message("Removed icon from control.", level="idle")
        return True

    def on_ctx_open_icon_picker(self) -> None:
        if not self.selected_node:
            return
        node = self.selected_node
        cur = node.attributes.get("imageMso", "HappyFace")
        IconPickerDialog(self, current_icon=cur, on_select=lambda v, n=node: self.apply_node_icon_mso(n, v))

    def on_open_custom_icons(self) -> None:
        CustomIconManagerDialog(self)

    def apply_node_position(self, node: RibbonNode, attr: str | None, target: str) -> bool:
        """Set or clear `insertAfterMso` / `insertBeforeMso` on a tab or group."""
        if not node or node.node_type not in ("tab", "group"):
            return False
        cleaned = target.strip()
        if not attr or not cleaned:
            if "insertAfterMso" not in node.attributes and "insertBeforeMso" not in node.attributes:
                return True
            self._push_tree_undo("Clear position")
            node.attributes.pop("insertAfterMso", None)
            node.attributes.pop("insertBeforeMso", None)
            self.refresh_tree_view()
            self.sync_model_to_code()
            where = "the Ribbon" if node.node_type == "tab" else "the tab"
            self.set_message(f"Position cleared: placed at the end of {where}.", level="idle")
            return True
        if " " in cleaned or any(ch in cleaned for ch in ('"', "'", "<", ">", "&")):
            messagebox.showwarning(
                "Invalid Target ID",
                "Built-in idMso targets cannot contain spaces or XML characters.",
                parent=self,
            )
            return False
        self._push_tree_undo(f"Set {attr}={cleaned}")
        node.attributes.pop("insertAfterMso", None)
        node.attributes.pop("insertBeforeMso", None)
        node.attributes[attr] = cleaned
        self.refresh_tree_view()
        self.sync_model_to_code()
        self.set_message(f"Position: {attr}='{cleaned}'", level="idle")
        return True

    def builtin_tabs(self) -> list[tuple[str, str, list[tuple[str, str]]]]:
        """Built-in tabs (and their groups) of the open document's Office host."""
        return builtin_tab_choices(self._office_host())

    def builtin_groups_of(self, tab: RibbonNode) -> list[tuple[str, str]]:
        tab_id = tab.attributes.get("idMso", "")
        return next((groups for tid, _l, groups in self.builtin_tabs() if tid == tab_id), [])

    def on_ctx_delete(self) -> None:
        node = self._resolve_selected_node()
        if not node or not node.parent:
            messagebox.showwarning("Notice", "Please select an element in the tree to delete.")
            return

        if not messagebox.askyesno("Confirm Deletion", f"Delete: '{node.display_text()}'?"):
            return

        deleted_name = node.display_text()
        self._push_tree_undo(f"Delete '{deleted_name}'")
        node.parent.remove_child(node)
        self.selected_node = None
        self.refresh_tree_view()
        self.sync_model_to_code()
        self.set_message(f"Deleted: '{deleted_name}'", level="idle")

    # =========================================================================
    # NODE CREATION & REORDERING
    # =========================================================================
    def _move_selected(self, delta: int) -> None:
        node = self._resolve_selected_node()
        if not node or not node.parent:
            self.set_message("Please select an element in the Explorer tree to move.", level="warning")
            return
        siblings = node.parent.children
        idx = siblings.index(node)
        new_idx = idx + delta
        if 0 <= new_idx < len(siblings):
            self._push_tree_undo(f"Move '{node.display_text()}'")
            siblings[idx], siblings[new_idx] = siblings[new_idx], siblings[idx]
            self.refresh_tree_view()
            self.sync_model_to_code()
            self.set_message(
                f"Moved '{node.display_text()}' {'up' if delta < 0 else 'down'}.",
                level="idle",
            )

    def on_move_up(self) -> None:
        self._move_selected(-1)

    def on_move_down(self) -> None:
        self._move_selected(1)

    def _selected_ancestor(self, node_type: str) -> RibbonNode | None:
        """Nearest node of `node_type` at or above the selection (any nesting depth)."""
        node = self.selected_node
        while node is not None:
            if node.node_type == node_type:
                return node
            node = node.parent
        return None

    def _get_target_tab(self) -> RibbonNode | None:
        selected_tab = self._selected_ancestor("tab")
        if selected_tab:
            return selected_tab
        tabs = [n for n in self.ribbon_model.children if n.node_type == "tab"]
        return tabs[0] if tabs else None

    def _get_target_group(self) -> RibbonNode | None:
        selected_group = self._selected_ancestor("group")
        if selected_group:
            return selected_group
        target_tab = self._get_target_tab()
        if target_tab:
            groups = [n for n in target_tab.children if n.node_type == "group"]
            if groups:
                return groups[0]
        return None

    def _collect_node_ids(self) -> set[str]:
        """Collect all non-empty node IDs present across the current Ribbon model."""
        ids: set[str] = set()

        def visit(node: RibbonNode) -> None:
            if node.node_id:
                ids.add(node.node_id)
            for child in node.children:
                visit(child)

        visit(self.ribbon_model)
        return ids

    def _next_unique_id(self, prefix: str, start: int = 1) -> tuple[int, str]:
        """Return `(index, unique_id)` starting at `start` without colliding across the model."""
        existing = self._collect_node_ids()
        idx = max(1, start)
        candidate = f"{prefix}{idx}"
        while candidate in existing:
            idx += 1
            candidate = f"{prefix}{idx}"
        return idx, candidate

    def _ask_new_node(
        self, node_type: str, title: str = "", positions=None, builtin_tabs=None
    ) -> NewNodeAnswer | None:
        """Ask the Label / XML ID (and position or built-in tab) of a new node."""
        return prompt_label_id_dialog(
            self,
            title or f"New {node_title(node_type)}",
            node_type,
            self._collect_node_ids(),
            positions=positions,
            builtin_tabs=builtin_tabs,
        )

    @staticmethod
    def _apply_position(node: RibbonNode, position: tuple[str, str] | None) -> None:
        if position:
            node.attributes[position[0]] = position[1]

    def _added(self, node: RibbonNode, hint: str = "") -> None:
        self.selected_node = node
        self.refresh_tree_view()
        self.sync_model_to_code()
        self.set_message(
            f"Added {node_title(node.node_type)} '{node.display_text()}' "
            f"(id='{node.node_id}'){hint}",
            level="success",
        )

    def on_add_tab(self, after: RibbonNode | None = None) -> None:
        """New Custom Tab (after `after` in the tree, else at the end); Groups come from its menu."""
        answer = self._ask_new_node(
            "tab", "New Custom Tab", positions=tab_position_choices(self.builtin_tabs())
        )
        if answer is None:
            return
        self._push_tree_undo(f"Add Tab '{answer.label}'")
        new_tab = RibbonNode("tab", answer.node_id, answer.label)
        self._apply_position(new_tab, answer.position)
        index = (
            self.ribbon_model.children.index(after) + 1
            if after is not None and after in self.ribbon_model.children
            else None
        )
        self.ribbon_model.add_child(new_tab, index=index)
        self._added(new_tab, " - right-click it to add a Group.")

    def on_add_builtin_group(self) -> None:
        """New Group in a built-in tab: reuses that tab's node when the design already has it."""
        answer = self._ask_new_node(
            "group", "New Group in Built-in Tab", builtin_tabs=self.builtin_tabs()
        )
        if answer is None:
            return
        self._push_tree_undo(f"Add Built-in Group '{answer.label}'")
        tab = next(
            (
                t
                for t in self.ribbon_model.children
                if t.node_type == "tab" and t.attributes.get("idMso") == answer.builtin_tab
            ),
            None,
        )
        if tab is None:
            tab_label = next(
                (label for tid, label, _g in self.builtin_tabs() if tid == answer.builtin_tab), ""
            )
            tab = RibbonNode("tab", answer.builtin_tab, tab_label)
            tab.attributes["idMso"] = answer.builtin_tab
            self.ribbon_model.add_child(tab)
        self._add_group_to(tab, answer, record_undo=False)

    def on_add_group(self) -> None:
        parent_tab = self._get_target_tab()
        if not parent_tab:
            messagebox.showwarning("Notice", "Please select a Tab before adding a Group.")
            return
        positions = None
        if "idMso" in parent_tab.attributes:
            positions = group_position_choices(self.builtin_groups_of(parent_tab))
        answer = self._ask_new_node("group", positions=positions)
        if answer is not None:
            self._add_group_to(parent_tab, answer)

    def _add_group_to(
        self, tab: RibbonNode, answer: NewNodeAnswer, record_undo: bool = True
    ) -> None:
        if record_undo:
            self._push_tree_undo(f"Add Group '{answer.label}'")
        new_grp = RibbonNode("group", answer.node_id, answer.label)
        self._apply_position(new_grp, answer.position)
        tab.add_child(new_grp)
        self._added(new_grp, " - right-click it to add controls.")

    def _add_control(self, node_type: str, attributes: dict | None = None) -> RibbonNode | None:
        """Add a control to the target Group; asks its Label + ID (a separator has neither)."""
        target_group = self._get_target_group()
        if not target_group:
            messagebox.showwarning(
                "Notice",
                f"Please select a Group before adding a {node_title(node_type)}.",
            )
            return None
        if node_type == "separator":
            sep_start = (
                len([c for c in target_group.children if c.node_type in ("separator", "menuSeparator")])
                + 1
            )
            _, sep_id = self._next_unique_id(f"sep_{_id_prefix(target_group)}_", start=sep_start)
            label = ""
        else:
            answer = self._ask_new_node(node_type)
            if answer is None:
                return None
            label, sep_id = answer.label, answer.node_id
        self._push_tree_undo(f"Add {node_title(node_type)} '{label or sep_id}'")
        new_node = RibbonNode(node_type, sep_id, label)
        new_node.attributes = dict(attributes or {})
        target_group.add_child(new_node)
        self._added(new_node)
        return new_node

    def on_add_button(self) -> None:
        self._add_control(
            "button",
            {"imageMso": "HappyFace", "size": "large", "showLabel": "true", "showImage": "true"},
        )

    def on_add_dropdown(self) -> None:
        self._add_control("dropDown", {"sizeString": "WWWWWWWW"})

    def on_add_editbox(self) -> None:
        self._add_control("editBox", {"sizeString": "WWWWWWWW"})

    def on_add_separator(self) -> None:
        self._add_control("separator")

    def on_add_menu(self) -> None:
        self._add_control("menu", {"imageMso": "GroupInsert", "size": "large"})

    def on_add_special_control(self, ctrl_type: str) -> None:
        self._add_control(ctrl_type)

    def on_apply_template(self, template_key: str) -> bool:
        """Merge a starter template into the current Ribbon model with unique IDs."""
        entry = STARTER_TEMPLATES.get(template_key)
        if not entry:
            return False
        tpl_title, tpl_xml = entry
        tpl_model, errors = xml_to_model(tpl_xml)
        if errors:
            self.set_message(f"Template error: {errors[0]}", level="error")
            return False
        self._push_tree_undo(f"Apply Template '{tpl_title}'")
        used_ids = self._collect_node_ids()
        last_added: RibbonNode | None = None
        for child in tpl_model.children:
            if child.node_type == "tab" and "idMso" in child.attributes:
                target_mso = child.attributes["idMso"]
                existing_tab = next(
                    (
                        t
                        for t in self.ribbon_model.children
                        if t.node_type == "tab" and t.attributes.get("idMso") == target_mso
                    ),
                    None,
                )
                if existing_tab is not None:
                    for grp in child.children:
                        cloned_grp = grp.clone(used_ids)
                        existing_tab.add_child(cloned_grp)
                        last_added = cloned_grp
                    continue
            cloned_child = child.clone(used_ids)
            self.ribbon_model.add_child(cloned_child)
            last_added = cloned_child
        if last_added is not None:
            self.selected_node = last_added
        self.refresh_tree_view()
        self.sync_model_to_code()
        self.set_message(f"Applied starter template: {tpl_title}", level="success")
        return True

    # =========================================================================
    # TREEVIEW REFRESH & SUMMARY STATS
    # =========================================================================
    def refresh_tree_view(self) -> None:
        # Rebuilding must not re-expand what the user collapsed: remember collapsed nodes
        # (by node identity) before the rows are recreated.
        collapsed = {
            node
            for node, iid in self._item_map.items()
            if self.tree.exists(iid) and not self.tree.item(iid, "open")
        }
        file_open = (
            bool(self.tree.item(self._file_row_id, "open"))
            if self._file_row_id and self.tree.exists(self._file_row_id)
            else True
        )
        file_was_selected = bool(self._file_row_id and self._file_row_id in self.tree.selection())
        doc_open = (
            bool(self.tree.item(self._doc_row_id, "open"))
            if self._doc_row_id and self.tree.exists(self._doc_row_id)
            else True
        )
        doc_was_selected = bool(self._doc_row_id and self._doc_row_id in self.tree.selection())
        previous_nodes = set(self._item_map)
        self._hovered_tree_item = None
        self.tree.delete(*self.tree.get_children())
        self._node_map = {}
        self._item_map = {}
        self._item_icon_key = {}
        self._hovered_dots_item = ""
        self._file_row_id = ""
        self._doc_row_id = ""
        self._hint_item = ""
        self._action_rows = set()
        self.tree.configure(cursor="arrow")
        # Rows are recreated: a pending/visible tooltip would describe a stale item.
        self.hover_tooltip.hide()
        if hasattr(self, "tree_gutter"):
            self.tree_gutter.clear_hover()
        self._tip_key = None
        self._tip_suppressed_row = ""

        def insert_icon_row(
            parent_id: str,
            icon_key: str,
            text: str,
            tags: tuple[str, ...] = (),
            open_state: bool = True,
        ) -> str:
            img = self._tree_row_icons.get(icon_key) or self.tree_icons.get(icon_key, "")
            kwargs: dict[str, object] = {"text": text, "open": open_state}
            if img:
                kwargs["image"] = img
            if tags:
                kwargs["tags"] = tags
            iid = self.tree.insert(parent_id, "end", **kwargs)
            self._item_icon_key[iid] = icon_key
            return iid

        # Top-level file row when a document is open, containing `<customUI>` -> tabs -> controls.
        if self.work_copy is not None:
            self._file_row_id = insert_icon_row(
                "",
                self._file_row_icon_key(),
                self._file_row_display_text(),
                tags=("file",),
                open_state=file_open,
            )
            file_parent_id = self._file_row_id
        else:
            file_parent_id = ""

        # The <customUI> node sits under the file row (or at root when previewing XML in isolation),
        # giving a direct selection target for Document (<customUI>) properties (Schema, onLoad).
        has_tree_root = (
            self.work_copy is not None
            or bool(self.ribbon_model.children)
            or bool(self.ribbon_model.active_preserved_tags())
        )
        if has_tree_root:
            self._doc_row_id = insert_icon_row(
                file_parent_id,
                "jump_xml",
                self._customui_row_display_text(),
                tags=("document",),
                open_state=doc_open,
            )
            root_id = self._doc_row_id
        else:
            root_id = file_parent_id

        pb = getattr(self.ribbon_model, "preserved_blocks", {})
        if pb.get("commands"):
            insert_icon_row(root_id, "shield", "Commands Interception [Preserved]", tags=("preserved",))
        if pb.get("qat"):
            insert_icon_row(root_id, "qat", "Quick Access Toolbar (QAT) [Preserved]", tags=("preserved",))

        def insert_recursive(node: RibbonNode, parent_id: str = "") -> None:
            for child in node.children:
                if child.node_type == "tab":
                    icon_key = "tab_builtin" if "idMso" in child.attributes else "tab"
                elif child.node_type == "dropDown":
                    icon_key = "dropdown"
                elif child.node_type == "editBox":
                    icon_key = "editbox"
                elif child.node_type in self.tree_icons:
                    icon_key = child.node_type
                else:
                    icon_key = "item"

                item_id = insert_icon_row(
                    parent_id,
                    icon_key,
                    child.display_text(),
                    open_state=child not in collapsed,
                )
                self._node_map[item_id] = child
                self._item_map[child] = item_id
                insert_recursive(child, item_id)
                if not child.children and child.node_type in _EMPTY_HINTS:
                    # Office hides a Tab without Groups and a Group without controls.
                    self.tree.insert(
                        item_id,
                        "end",
                        text=f" {_EMPTY_HINTS[child.node_type]}",
                        tags=("hint",),
                    )

        insert_recursive(self.ribbon_model, root_id)

        if pb.get("contextualTabs"):
            insert_icon_row(root_id, "contextual", "Contextual Tabs [Preserved]", tags=("preserved",))
        if pb.get("backstage"):
            insert_icon_row(root_id, "backstage", "Backstage View (File Menu) [Preserved]", tags=("preserved",))

        self.tree.tag_configure("preserved", foreground="#475569", font=("Segoe UI", 10, "italic"))
        self.tree.tag_configure("file", foreground=C_TEXT_PRIMARY, font=("Segoe UI", 10))
        self.tree.tag_configure("document", foreground=C_TEXT_PRIMARY, font=("Segoe UI", 10))
        self.tree.tag_configure("hint", foreground=C_TEXT_MUTED, font=("Segoe UI", 9, "italic"))
        self._refresh_document_status()

        if self.selected_node and self.selected_node in self._item_map:
            item_id = self._item_map[self.selected_node]
            self.tree.selection_set(item_id)
            # see() expands every ancestor: do it for a NEW node (reveal what was just added),
            # but never re-open branches the user collapsed around an existing node.
            ancestor = self.tree.parent(item_id)
            while ancestor and self.tree.item(ancestor, "open"):
                ancestor = self.tree.parent(ancestor)
            if not ancestor or self.selected_node not in previous_nodes:
                self.tree.see(item_id)
        elif doc_was_selected and self._doc_row_id and self.tree.exists(self._doc_row_id):
            self.tree.selection_set(self._doc_row_id)
        elif file_was_selected and self._file_row_id and self.tree.exists(self._file_row_id):
            self.tree.selection_set(self._file_row_id)
        self._update_action_glyphs()
        self._refresh_properties_inspector()

    def _update_tree_hint(self) -> None:
        """Muted guidance row inside the document root when no tabs/preserved blocks exist."""
        if not hasattr(self, "tree"):
            return
        if self.work_copy is None:
            text = ""
        elif not self.ribbon_model.children and not self.ribbon_model.active_preserved_tags():
            text = "Right-click <customUI> or Insert → New Custom Tab / Built-in Group"
        else:
            text = ""
        if self._hint_item and self.tree.exists(self._hint_item):
            if not text:
                self.tree.delete(self._hint_item)
                self._hint_item = ""
            elif self.tree.item(self._hint_item, "text").strip() != text:
                self.tree.item(self._hint_item, text=f" {text}")
            if hasattr(self, "tree_gutter"):
                self.tree_gutter.schedule_redraw()
            return
        if text:
            parent_id = (
                self._doc_row_id
                if self._doc_row_id and self.tree.exists(self._doc_row_id)
                else ""
            )
            self._hint_item = self.tree.insert(
                parent_id, "end", text=f" {text}", tags=("hint",)
            )
            if hasattr(self, "tree_gutter"):
                self.tree_gutter.schedule_redraw()

    def _schedule_xml_check(self, delay_ms: int = 90) -> None:
        if self._xml_check_after_id is not None:
            try:
                self.after_cancel(self._xml_check_after_id)
            except Exception:
                pass
        self._xml_check_after_id = self.after(delay_ms, self._run_scheduled_xml_check)

    def _run_scheduled_xml_check(self) -> None:
        self._xml_check_after_id = None
        if self.winfo_exists():
            self._check_live_xml_status()
            self.update_live_preview()

    def _format_vba_snapshot_message(
        self, snapshot: VbaProjectSnapshot
    ) -> tuple[str, str, str]:
        """Return `(message_text, level, tooltip_detail)` summarizing COM scan & callback links."""
        callbacks = extract_ribbon_callbacks(self.ribbon_model)
        mod_cnt = len(snapshot.modules)
        sub_cnt = len(snapshot.all_procedures)
        host_map = {"excel": "Excel", "word": "Word", "powerpoint": "PowerPoint"}
        host_disp = host_map.get(snapshot.host_app.lower(), snapshot.host_app)
        report = analyze_callback_links(callbacks, snapshot)
        src_mode = "Active open session" if snapshot.opened_from_active else "COM background"
        header_line = f"{host_disp} ({src_mode}): {mod_cnt} module(s), {sub_cnt} proc(s)"

        if report.total == 0:
            return (
                f"VBA ({host_disp}): {mod_cnt} module(s), {sub_cnt} proc(s)",
                "success",
                f"{header_line}\nNo Ribbon callbacks assigned.",
            )

        if report.missing:
            miss_n = len(report.missing)
            preview = ", ".join(report.missing[:4])
            if miss_n > 4:
                preview += f" (+{miss_n - 4})"
            detail_lines = [header_line, f"Missing in VBA: {preview}"]
            if report.incompatible:
                detail_lines.append(
                    f"Needs IRibbonControl signature: {', '.join(report.incompatible[:4])}"
                )
            return (
                f"VBA ({host_disp}): {report.linked}/{report.total} callbacks linked ({miss_n} missing)",
                "warning",
                "\n".join(detail_lines),
            )

        if report.incompatible:
            sig_n = len(report.incompatible)
            preview = ", ".join(report.incompatible[:4])
            if sig_n > 4:
                preview += f" (+{sig_n - 4})"
            return (
                f"VBA ({host_disp}): {report.linked}/{report.total} found ({sig_n} need sig)",
                "warning",
                f"{header_line}\nSignature update needed: {preview}",
            )

        return (
            f"VBA ({host_disp}): {mod_cnt} module(s), {sub_cnt} proc(s) • {report.linked}/{report.total} linked",
            "success",
            f"{header_line}\nAll {report.total} Ribbon callback(s) matched with valid signatures.",
        )

    def _check_live_xml_status(self) -> None:
        """Inspect live XML Editor text and report unsynced edits or syntax/schema issues."""
        xml_text = self.xml_pane.get_text().strip()
        if xml_text:
            self._set_xml_schema_version(self._detect_xml_schema_version(xml_text))
        self._refresh_document_status()
        if not xml_text:
            self.xml_pane.set_error_lines({})
            self._xml_alert_active = True
            self.set_message("XML Editor is empty", level="warning")
            return

        err_lines = find_validation_error_lines(xml_text)
        self.xml_pane.set_error_lines(err_lines)
        issues = validate_ribbon_xml(xml_text)
        if any("[Syntax Error]" in msg for msg in issues):
            self._xml_alert_active = True
            self.set_message(
                "XML Syntax Error",
                level="error",
                detail="\n".join(issues[:5]),
            )
            return

        if issues:
            self._xml_alert_active = True
            critical = any(
                marker in msg
                for msg in issues
                for marker in ("[Duplicate ID]", "[Structure]", "[Schema]", "[Invalid Macro]")
            )
            cnt = len(issues)
            self.set_message(
                f"XML Schema: {cnt} issue{'s' if cnt != 1 else ''} found",
                level="error" if critical else "warning",
                detail="\n".join(issues[:5]),
            )
            return

        if xml_text != self._synced_xml_text:
            self._xml_alert_active = True
            self.set_message(
                "XML modified (not synced to Visual Tree)",
                level="warning",
                detail=(
                    "The XML Editor and the Visual Tree differ.\n"
                    "Save writes the XML Editor content. Click 'Sync to Visual' to apply it "
                    "to the tree, or edit the tree and accept the overwrite prompt."
                ),
            )
            return

        if self._xml_alert_active:
            self._xml_alert_active = False
            self.set_message("XML matches Visual Tree", level="success")

    # =========================================================================
    # DUAL-ENGINE CODE SYNCHRONIZATION & XML TOOLS
    # =========================================================================
    def sync_model_to_code(self) -> None:
        if self._syncing_code:
            return
        self._syncing_code = True
        try:
            editor_text = self.xml_pane.get_text().strip()
            if editor_text and editor_text != self._synced_xml_text and not messagebox.askyesno(
                "Unsynced XML Edits",
                "The XML Editor contains manual edits that were not synced to the Visual Tree.\n\n"
                "Overwrite them with the Visual Tree changes?\n"
                "(No = keep your XML edits; click 'Sync to Visual' later to apply them.)",
                icon="warning",
                parent=self,
            ):
                # The caller's own status ("Renamed…", "Selected…") follows right after; run the
                # divergence check later so this warning is the message left on screen.
                self._xml_alert_active = True
                self._schedule_xml_check(delay_ms=150)
            else:
                xml_str = model_to_xml(self.ribbon_model, namespace=self._xml_namespace)
                self._synced_xml_text = xml_str.strip()
                self._xml_alert_active = False
                self.xml_pane.set_text(xml_str)
                self.xml_pane.set_error_lines({})

            self._refresh_macro_manager()
            self._refresh_properties_inspector()
            self.update_live_preview()
            self._refresh_document_status()
        finally:
            self._syncing_code = False

    def _apply_xml_to_model(self, xml_text: str) -> bool:
        """Validate, parse, and load XML text into Visual Tree, VBA pane, and Live Preview."""
        if not xml_text:
            self.set_message("XML editor is empty.", level="warning")
            messagebox.showwarning("Notice", "XML editor is empty.")
            return False

        issues = validate_ribbon_xml(xml_text)
        if any("[Syntax Error]" in err for err in issues):
            self.xml_pane.set_error_lines(find_validation_error_lines(xml_text))
            self.set_message(
                "XML Syntax Error — cannot synchronize",
                level="error",
                detail="\n".join(issues[:5]),
            )
            messagebox.showerror("XML Syntax Error", "\n\n".join(issues))
            return False

        new_model, errors = xml_to_model(xml_text)
        if errors:
            self.set_message(
                "XML Parse Error — cannot synchronize",
                level="error",
                detail="\n".join(errors[:5]),
            )
            messagebox.showerror("XML Parse Error", "\n".join(errors))
            return False

        self._push_tree_undo("Sync XML to Visual Tree")
        self._set_xml_schema_version(self._detect_xml_schema_version(xml_text))
        self.ribbon_model = new_model
        self.selected_node = None
        self._synced_xml_text = self.xml_pane.get_text().strip()
        self.xml_pane.set_error_lines(find_validation_error_lines(xml_text))
        self.refresh_tree_view()
        self._refresh_macro_manager()
        self.highlight_xml_syntax()
        self.update_live_preview()
        self._refresh_document_status()
        if issues:
            self._xml_alert_active = True
            critical = any(
                marker in msg
                for msg in issues
                for marker in ("[Duplicate ID]", "[Structure]", "[Schema]", "[Invalid Macro]")
            )
            cnt = len(issues)
            self.set_message(
                f"Synchronized XML into Visual Tree ({cnt} issue{'s' if cnt != 1 else ''} found).",
                level="error" if critical else "warning",
                detail="\n".join(issues[:5]),
            )
        else:
            self._xml_alert_active = False
            self.set_message("Synchronized XML into Visual Tree.", level="success")
        return True

    def on_sync_xml_to_model(self, quiet: bool = False) -> None:
        if not self._apply_xml_to_model(self.xml_pane.get_text()):
            return
        if not quiet:
            messagebox.showinfo("Success", "Successfully parsed XML and synchronized to Visual Tree!")

    def on_find_xml(self) -> None:
        self.xml_pane.open_find_bar(replace=False)

    def on_replace_xml(self) -> None:
        self.xml_pane.open_replace_bar()

    def on_go_to_line(self) -> None:
        self.xml_pane.open_goto_bar()

    def _on_xml_edited(self) -> None:
        self._schedule_xml_check(delay_ms=40)

    def on_import_xml_file(self) -> bool:
        path = filedialog.askopenfilename(
            parent=self,
            title="Import Ribbon XML File",
            filetypes=[("XML Files (*.xml)", "*.xml"), ("All Files (*.*)", "*.*")],
        )
        if not path:
            return False
        try:
            with open(path, "r", encoding="utf-8-sig") as f:
                raw_xml = f.read()
        except OSError as exc:
            messagebox.showerror("Import Error", f"Failed to read XML file:\n{exc}", parent=self)
            return False
        self.xml_pane.set_text(raw_xml)
        return self._apply_xml_to_model(raw_xml)

    def on_export_xml_file(self) -> bool:
        xml_text = self.xml_pane.get_text().strip()
        if not xml_text:
            messagebox.showwarning("Empty XML", "There is no Ribbon XML to export.", parent=self)
            return False
        dest = filedialog.asksaveasfilename(
            parent=self,
            title="Export Ribbon XML File",
            initialfile=self._xml_part_label,
            defaultextension=".xml",
            filetypes=[("XML Files (*.xml)", "*.xml"), ("All Files (*.*)", "*.*")],
        )
        if not dest:
            return False
        try:
            with open(dest, "w", encoding="utf-8") as f:
                f.write(xml_text + "\n")
            self.set_message(f"Exported XML: {os.path.basename(dest)}", level="success")
            return True
        except OSError as exc:
            messagebox.showerror("Export Error", f"Failed to write XML file:\n{exc}", parent=self)
            return False

    def on_format_xml(self) -> None:
        xml_text = self.xml_pane.get_text()
        was_synced = xml_text.strip() == self._synced_xml_text
        try:
            formatted_xml = format_xml_string(xml_text)
            if was_synced:
                self._synced_xml_text = formatted_xml.strip()
            self.xml_pane.set_text(formatted_xml)
            self.set_message("Formatted XML with standard indentation.", level="success")
        except Exception as e:
            self.set_message("XML Format Error", level="error", detail=str(e))
            messagebox.showerror("Format Error", f"Cannot format XML: {str(e)}")

    def on_copy_xml(self) -> None:
        xml_text = self.xml_pane.get_text()
        self.clipboard_clear()
        self.clipboard_append(xml_text)
        self.set_message("Copied Ribbon XML to Clipboard.", level="success")

    def on_validate_xml(self) -> None:
        xml_text = self.xml_pane.get_text()
        self.xml_pane.set_error_lines(find_validation_error_lines(xml_text))
        issues = validate_ribbon_xml(xml_text)
        if not issues:
            self.set_message(
                "✓ XML Valid! Schema complies with Office RibbonX standard.",
                level="success",
            )
            schema_desc = (
                "Office 2007 Schema (customUI)"
                if self._detect_xml_schema_version(xml_text) == OFFICE_2007_NS
                else "Office 2010+ Schema (customUI14)"
            )
            messagebox.showinfo(
                "Validation Succeeded",
                "✓ Ribbon XML is completely valid!\n\n"
                "- No syntax errors detected.\n"
                "- No duplicate control IDs.\n"
                f"- Structure complies with {schema_desc}.",
            )
        else:
            err_msg = "\n\n".join(issues)
            critical = any(
                marker in msg
                for msg in issues
                for marker in (
                    "[Syntax Error]", "[Duplicate ID]", "[Structure]", "[Schema]", "[Invalid Macro]"
                )
            )
            self.set_message(
                f"Validation found {len(issues)} issue(s).",
                level="error" if critical else "warning",
                detail="\n".join(issues[:6]),
            )
            messagebox.showerror(
                "Validation Issues Found",
                f"Found {len(issues)} issue(s) that require attention:\n\n{err_msg}",
            )

    # =========================================================================
    # OFFICE DOCUMENT I/O & PACKAGE DISPATCH
    # =========================================================================
    def on_open_file(self) -> None:
        p = filedialog.askopenfilename(
            filetypes=[
                (
                    "Office Documents & Templates (*.xlsx, *.xlsm, *.docx, *.docm, *.pptx, *.pptm)",
                    "*.xlsx *.xlsm *.xlam *.docx *.docm *.dotm *.pptx *.pptm *.ppam *.xltx *.xltm *.potx *.potm",
                ),
                ("Excel Workbooks (*.xlsx, *.xlsm, *.xlam)", "*.xlsx *.xlsm *.xlam *.xltx *.xltm"),
                ("Word Documents (*.docx, *.docm)", "*.docx *.docm *.dotx *.dotm"),
                ("PowerPoint Presentations (*.pptx, *.pptm)", "*.pptx *.pptm *.ppam *.potx *.potm"),
                ("All Files (*.*)", "*.*"),
            ]
        )
        if p and self._confirm_leave_document("opening another file"):
            self.load_office_file(p)

    def _open_recent_file(self, path: str) -> None:
        if not os.path.exists(path):
            remove_recent_file(path)
            messagebox.showwarning(
                "File Not Found",
                f"Recent file no longer exists:\n{path}",
                parent=self,
            )
            return
        if self._confirm_leave_document("opening another file"):
            self.load_office_file(path)

    def load_office_file(self, path: str) -> None:
        """
        Open `path`: copy it ONCE into the hidden working copy, then rebuild the Ribbon
        hierarchy & icons (memory layer) from that working copy.
        """
        filename = os.path.basename(path)
        if not self._attach_document(path):
            return

        self._tree_undo_stack.clear()
        self._tree_redo_stack.clear()
        self._detected_host = None
        self._detected_macro_enabled = None
        if hasattr(self, "properties_inspector"):
            self.properties_inspector.clear_selection()
        self._set_xml_schema_version(OFFICE_2010_NS)
        try:
            add_recent_file(path)
        except Exception:
            pass

        try:
            pkg = read_office_package(self.work_copy.path)
            self._detected_host = pkg.host_app
            self._detected_macro_enabled = pkg.is_macro_enabled
            self.custom_icons.clear()
            for img_stem, raw_img in pkg.custom_images.items():
                self.register_custom_icon(img_stem, raw_img)

            if pkg.xml_path:
                self._set_xml_schema_version(
                    self._detect_xml_schema_version(pkg.xml_content, pkg.xml_path)
                )
                xml_content = pkg.xml_content
                self.xml_pane.set_text(xml_content)
                self.xml_pane.set_error_lines(find_validation_error_lines(xml_content))
                new_model, _errors = xml_to_model(xml_content)

                if new_model and len(new_model.children) > 0:
                    self.ribbon_model = new_model
                    self.selected_node = None
                    self._synced_xml_text = self.xml_pane.get_text().strip()
                    self._xml_alert_active = False
                    self.refresh_tree_view()
                    self._refresh_macro_manager()
                    self.update_live_preview()

                    tabs_cnt = len(
                        [n for n in self.ribbon_model.children if n.node_type == "tab"]
                    )
                    groups_cnt = sum(
                        len([g for g in t.children if g.node_type == "group"])
                        for t in self.ribbon_model.children
                    )
                    imgs_cnt = len(self.custom_icons)
                    self.set_message(
                        f"Loaded: {filename} ({tabs_cnt} tabs, {groups_cnt} groups, {imgs_cnt} custom images)",
                        level="success",
                        detail=f"File: {path}\nPart: {pkg.xml_path}",
                    )

                    active_pres = self.ribbon_model.active_preserved_tags()
                    info_msg = (
                        f"Successfully imported existing Custom UI from:\n{filename}\n\n"
                        f"• Target Spec: {pkg.xml_path}\n"
                        f"• Extracted: {tabs_cnt} Tab(s), {groups_cnt} Group(s) into Visual Tree\n"
                        f"• Custom PNG Images: {imgs_cnt} loaded into Icon Manager\n"
                    )
                    if active_pres:
                        info_msg += (
                            f"• Preserved Advanced XML: {', '.join(active_pres)} "
                            "(Lossless Round-Trip)\n"
                        )
                    info_msg += (
                        "• XML code loaded into the XML Editor\n"
                        "• Link controls to VBA Subs via Tools ▸ Macro Manager..."
                    )
                    self._mark_saved_state()
                    messagebox.showinfo("Custom UI Imported", info_msg)
                    return

                # Never keep the previous file's tree: a later tree edit would overwrite this
                # file's XML with it. The tree now holds only what was parsed (preserved blocks).
                self.ribbon_model = new_model
                self.selected_node = None
                self.refresh_tree_view()
                self._synced_xml_text = ""
                self._xml_alert_active = False
                self.update_live_preview()
                self.set_message(
                    f"Loaded: {filename} (Custom XML in Editor)",
                    level="warning",
                    detail=f"File: {path}\nPart: {pkg.xml_path}",
                )
                self._mark_saved_state()
                messagebox.showinfo(
                    "Custom UI Detected",
                    f"Found '{pkg.xml_path}' in {filename}.\n\n"
                    "The full XML code has been loaded into the XML Editor.",
                )
                return

            # No Custom UI in this file: start from an empty Ribbon (no previous design carried
            # over) - use New Custom Tab / New Group in Built-in Tab to begin.
            self.ribbon_model = RibbonNode("root", "customUI")
            self.selected_node = None
            self.xml_pane.set_text("")
            self.xml_pane.set_error_lines({})
            self._synced_xml_text = ""
            self._xml_alert_active = False
            self.refresh_tree_view()
            self.update_live_preview()
            self.set_message(
                f"Loaded: {filename} (No Custom UI found)",
                level="idle",
                detail=f"File: {path}",
            )
            self._mark_saved_state("")
            messagebox.showinfo(
                "Document Loaded",
                f"Document '{filename}' has no Custom Ribbon UI yet.\n\n"
                "Start with 'New Custom Tab' or 'New Group in Built-in Tab' (from the header "
                "or right-click menu in the Explorer), then click 'Save' "
                f"to write it into '{os.path.basename(self.output_path)}'.",
            )
        except Exception as e:
            if self.work_copy is not None:
                self.work_copy.discard()
                self.work_copy = None
            self._detected_host = None
            self._detected_macro_enabled = None
            self._refresh_document_status()
            self.set_message("Error loading Office document.", level="error", detail=str(e))
            messagebox.showerror("Error", f"Failed to read Office document:\n{str(e)}")

    def on_remove_custom_ui(self) -> None:
        """Clear the whole Custom UI from the in-memory design (written on the next Save)."""
        if not messagebox.askyesno(
            "Remove Custom UI",
            "Remove the whole Custom UI from this design (tabs, Ribbon XML and custom PNG icons)?\n\n"
            "Changes are applied to the file when you click Save.",
            icon="warning",
        ):
            return
        self._push_tree_undo("Remove Custom UI")
        self.ribbon_model = RibbonNode("root", "customUI")
        self.selected_node = None
        if hasattr(self, "properties_inspector"):
            self.properties_inspector.clear_selection()
        self.custom_icons.clear()
        self.xml_pane.set_text("")
        self.xml_pane.set_error_lines({})
        self._synced_xml_text = ""
        self._xml_alert_active = False
        self.refresh_tree_view()
        self._refresh_macro_manager()
        self.update_live_preview()
        self._refresh_document_status()
        self.set_message(
            "Custom UI removed from the design - click Save to apply changes.",
            level="warning",
        )

    def _missing_custom_image_refs(self, xml_text: str) -> list[str]:
        """Return `image="..."` IDs used in `xml_text` that have no PNG in the Icon Manager."""
        try:
            root = ET.fromstring(xml_text.strip())
        except ET.ParseError:
            return []
        refs = {el.attrib["image"] for el in root.iter() if el.attrib.get("image")}
        return sorted(refs - set(self.custom_icons))

    def _confirm_ribbon_xml_for_save(self, xml_code: str) -> bool:
        """Block critical XML issues; confirm non-fatal warnings. Empty XML = save without UI."""
        if not xml_code:
            return messagebox.askyesno(
                "Save Without Custom UI?",
                "The XML Editor is empty.\n\n"
                "Save the document with ALL Custom UI (Ribbon XML & custom icons) removed?",
                icon="warning",
            )

        issues = validate_ribbon_xml(xml_code)
        if any(m in err for err in issues for m in ("[Syntax Error]", "[Duplicate ID]", "[Schema]")):
            self.set_message(
                f"Save blocked: {len(issues)} XML issue(s)",
                level="error",
                detail="\n".join(issues[:6]),
            )
            messagebox.showerror(
                "Invalid XML",
                "Cannot save due to critical issues in XML code:\n\n" + "\n\n".join(issues),
            )
            return False

        warnings: list[str] = [msg for msg in issues if "[Invalid Macro]" in msg]
        missing_imgs = self._missing_custom_image_refs(xml_code)
        if missing_imgs:
            warnings.append(
                f"[Missing Icon] No PNG loaded for image ID(s): {', '.join(missing_imgs)}. "
                "Those controls will show no icon."
            )
        if warnings and not messagebox.askyesno(
            "Save With Warnings?",
            "The ribbon will load, but these controls will not work as expected:\n\n"
            + "\n\n".join(warnings)
            + "\n\nSave anyway?",
            icon="warning",
        ):
            self.set_message(
                f"Save cancelled: {len(warnings)} warning(s)",
                level="warning",
                detail="\n".join(warnings[:6]),
            )
            return False
        return True

    def _prepare_for_save(self) -> tuple[str, str] | None:
        """Run pre-save barrier: VBA idle check, active copy, pending UI flush, freshness & XML checks."""
        if not self._ensure_vba_idle("save"):
            return None
        work_path = self._active_work_path()
        if not work_path or self.work_copy is None:
            messagebox.showwarning(
                "No Office Document",
                "Please open an Office document first.",
                parent=self,
            )
            return None
        if hasattr(self, "properties_inspector"):
            self.properties_inspector.flush_pending_edits()
        if not self._ensure_work_copy_fresh():
            return None
        xml_code = self.xml_pane.get_text().strip()
        if not self._confirm_ribbon_xml_for_save(xml_code):
            return None
        return work_path, xml_code

    def _write_ribbon_package(
        self, work_path: str, dest: str, xml_code: str, action_label: str
    ) -> bool:
        """Build, verify, and atomically write customUI/cleaned package to `dest`."""
        try:
            if xml_code:
                inject_office_package(
                    work_path,
                    dest,
                    xml_code,
                    self.custom_icons,
                    xml_path=self._xml_part_package_path(),
                )
            else:
                clean_office_package(work_path, dest)
            return True
        except PermissionError as e:
            self.set_message(
                f"{action_label} failed: file in use or read-only.",
                level="error",
                detail=str(e),
            )
            messagebox.showerror("File in Use", str(e), parent=self)
            return False
        except ValueError as e:
            self.set_message(
                f"{action_label} blocked: choose another file name.",
                level="error",
                detail=str(e),
            )
            messagebox.showerror("Choose Another File", str(e), parent=self)
            return False
        except Exception as e:
            self.set_message(f"{action_label} failed.", level="error", detail=str(e))
            messagebox.showerror(
                f"{action_label} Error",
                f"An error occurred while saving:\n{str(e)}",
                parent=self,
            )
            return False

    def _complete_save_state(self, dest: str, action_label: str, xml_code: str) -> None:
        """Synchronize working copy, clean state flags, and status feedback after a successful write."""
        current_src = self.work_copy.source_path if self.work_copy is not None else ""
        same_target = bool(
            current_src
            and os.path.normcase(os.path.abspath(dest)) == os.path.normcase(os.path.abspath(current_src))
        )
        if same_target and self.work_copy is not None:
            self.work_copy.acknowledge_source()
            self._output_confirmed = True
            self._last_saved_at = time.strftime("%H:%M")
            self._vba_dirty = False
            self._mark_saved_state()
        else:
            # Create-then-switch: keep old_copy intact unless new_copy attaches cleanly.
            old_copy = self.work_copy
            try:
                new_copy = create_work_copy(dest)
            except Exception as exc:
                self.set_message(
                    f"{action_label}: saved '{os.path.basename(dest)}', but failed to re-attach.",
                    level="warning",
                    detail=str(exc),
                )
                messagebox.showwarning(
                    "Workspace Switch Warning",
                    f"The document was saved to:\n{dest}\n\n"
                    f"However, the studio could not switch its working copy:\n{exc}\n\n"
                    "You remain attached to the previous working copy.",
                    parent=self,
                )
                return
            self.work_copy = new_copy
            self.output_path = dest
            self._output_confirmed = True
            self._session_backed_up = True
            self._last_saved_at = time.strftime("%H:%M")
            self._vba_dirty = False
            self._mark_saved_state()
            self._refresh_macro_manager()
            self._refresh_document_status()
            add_recent_file(dest)
            if old_copy is not None and old_copy.path != new_copy.path:
                old_copy.discard()

        content = (
            f"Ribbon {self._xml_part_label} + {len(self.custom_icons)} custom PNG icon(s)"
            if xml_code
            else "No Custom UI (removed)"
        )
        self.set_message(
            f"{action_label}: {os.path.basename(dest)}",
            level="success",
            detail=(
                f"Saved to: {dest}\n"
                f"Content: {content}"
            ),
        )

    def on_save(self) -> bool:
        """
        Save changes directly back to the currently opened document.
        Creates a deduplicated per-document backup before overwriting an existing file.
        """
        prepared = self._prepare_for_save()
        if prepared is None or self.work_copy is None:
            return False
        work_path, xml_code = prepared

        src = self.work_copy.source_path
        dest = self.output_path or src
        if (
            os.path.normcase(os.path.abspath(dest)) != os.path.normcase(os.path.abspath(src))
            and os.path.exists(dest)
            and not self._output_confirmed
        ):
            if not messagebox.askyesno(
                "Replace Existing File?",
                f"'{os.path.basename(dest)}' already exists.\n\n"
                "Replace it with the current document?",
                icon="warning",
                parent=self,
            ):
                self.set_message(
                    f"Save cancelled: '{os.path.basename(dest)}' kept unchanged.", level="warning"
                )
                return False

        if os.path.exists(dest):
            if create_session_backup(dest):
                self._session_backed_up = True

        if not self._write_ribbon_package(work_path, dest, xml_code, "Save"):
            return False

        self._complete_save_state(dest, "Saved", xml_code)
        return True

    def on_save_as(self) -> bool:
        """
        Save the document with its Custom UI to a new file name or directory path,
        strictly preserving the original file format/extension.
        """
        prepared = self._prepare_for_save()
        if prepared is None or self.work_copy is None:
            return False
        work_path, xml_code = prepared

        current_src = self.work_copy.source_path
        initial_dir = os.path.dirname(current_src)
        initial_name = os.path.basename(current_src)
        ext = os.path.splitext(initial_name)[1].lower()

        dest = filedialog.asksaveasfilename(
            initialdir=initial_dir,
            initialfile=initial_name,
            defaultextension=ext,
            filetypes=[
                (f"Office Document (*{ext})", f"*{ext}"),
            ],
            parent=self,
        )
        if not dest:
            return False

        dest_root, dest_ext = os.path.splitext(dest)
        if not dest_ext:
            dest = f"{dest_root}{ext}"
            dest_ext = ext
        elif dest_ext.lower() != ext:
            self.set_message(
                f"Save As blocked: file format must remain '{ext}'.",
                level="error",
            )
            messagebox.showerror(
                "Invalid File Format",
                f"Save As only allows changing the file name and directory path.\n\n"
                f"The file format must remain '{ext}' (received '{dest_ext}').",
                parent=self,
            )
            return False

        # If user picked the exact same file, run regular Save (no extra confirm dialog)
        if os.path.normcase(os.path.abspath(dest)) == os.path.normcase(os.path.abspath(current_src)):
            return self.on_save()

        if os.path.exists(dest):
            create_session_backup(dest)

        if not self._write_ribbon_package(work_path, dest, xml_code, "Save As"):
            return False

        self._complete_save_state(dest, "Saved As", xml_code)
        return True

    def on_test_in_office(self) -> bool:
        """Save the active document (if needed) and launch it in its Office host app."""
        if self.work_copy is None:
            messagebox.showwarning(
                "No Office Document",
                "Please open an Office document first before testing in Office.",
                parent=self,
            )
            return False
        target = self.output_path or self.work_copy.source_path
        if self.is_dirty() or not os.path.exists(target):
            if not self.on_save():
                return False
        try:
            launch_document_in_office(target)
            self.set_message(
                f"Launched in Office: {os.path.basename(target)}",
                level="success",
                detail=f"Opened {target} in its default Office application.",
            )
            return True
        except Exception as exc:
            self.set_message("Failed to launch in Office.", level="error", detail=str(exc))
            messagebox.showerror(
                "Launch Error",
                f"Could not open '{os.path.basename(target)}' in Office:\n{exc}",
                parent=self,
            )
            return False

    def on_restore_backup(self) -> bool:
        """Restore the most recent session backup of the active document atomically."""
        if self.work_copy is None:
            return False
        if not self._ensure_vba_idle("restore"):
            return False
        src = self.work_copy.source_path
        is_open, app_hint = check_file_open_by_other_app(src)
        if is_open:
            messagebox.showerror(
                "File in Use",
                f"Cannot restore '{os.path.basename(src)}' while it is open in {app_hint}.\n\n"
                "Please close it and try again.",
                parent=self,
            )
            return False
        backups = list_session_backups(src)
        if not backups:
            messagebox.showinfo(
                "No Session Backups",
                f"No session backups were found for '{os.path.basename(src)}'.",
                parent=self,
            )
            return False
        latest = backups[0]
        try:
            verify_office_package(latest)
        except Exception as exc:
            messagebox.showerror(
                "Corrupt Backup",
                f"The selected backup '{os.path.basename(latest)}' is not a valid Office package:\n{exc}",
                parent=self,
            )
            return False
        if not messagebox.askyesno(
            "Restore Session Backup?",
            f"Restore '{os.path.basename(src)}' from backup:\n{os.path.basename(latest)}?\n\n"
            "Current unsaved changes in the studio will be replaced by the backup.",
            icon="warning",
            parent=self,
        ):
            return False
        old_copy = self.work_copy
        try:
            create_session_backup(src, tag="pre_restore", force=True)
            atomic_copy_file(latest, src, protect=(old_copy.path,))
            old_copy.discard()
            self.work_copy = None
            self.load_office_file(src)
            self.set_message(
                f"Restored backup: {os.path.basename(latest)}",
                level="success",
            )
            return True
        except Exception as exc:
            messagebox.showerror(
                "Restore Failed",
                f"Failed to restore session backup:\n{exc}",
                parent=self,
            )
            return False
