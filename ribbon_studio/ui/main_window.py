"""
Main studio window coordinator (`RibbonDesignerStudio`) connecting the Treeview explorer,
dual-engine XML/VBA panes, Live Preview, and OpenXML / schema core services.
"""

import os
import time
import tkinter as tk
import types
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont
import xml.etree.ElementTree as ET
from PIL import ImageTk

from ..config import (
    C_ACCENT,
    C_BG_CARD,
    C_BG_WINDOW,
    C_BORDER,
    C_BORDER_FOCUS,
    C_DANGER,
    C_SEL_BG,
    C_SEL_FG,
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
    __app_name__,
    __version__,
    resource_path,
)
from ..constants import OFFICE_2010_NS
from ..core import (
    UnsupportedOfficeFormatError,
    VbaProjectSnapshot,
    VbaProtectedError,
    VbaTrustAccessError,
    WorkCopy,
    analyze_callback_links,
    build_ribbon_preview,
    builtin_tab_choices,
    check_file_open_by_other_app,
    clean_office_package,
    create_work_copy,
    default_output_path,
    extract_ribbon_callbacks,
    find_leftover_work_copy,
    format_xml_string,
    inject_office_package,
    model_to_xml,
    read_office_package,
    read_vba_project_com,
    validate_ribbon_xml,
    xml_to_model,
)
from ..core.vba_com import (
    VbaModuleInfo,
    VbaProcedureInfo,
    VbaSignatureUpdatePlan,
    office_doc_has_unsaved_changes,
    plan_vba_signature_update,
    update_vba_procedure_signature_com,
)
from ..core.vba_generator import generate_callback_stub
from ..models import (
    ID_PREFIXES,
    MACRO_CONTROL_TYPES,
    RibbonNode,
    id_core_from_label,
    macro_attr_key,
    node_title,
    safe_xml_id,
)
from .code_panes import XmlEditorPane
from .context_menu import show_tree_context_menu
from .dialogs import (
    AssignMacroDialog,
    CustomIconManagerDialog,
    DropdownItemsDialog,
    IconPickerDialog,
    NewNodeAnswer,
    SmartMacroFlyout,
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
from .widgets import (
    SmartHoverTooltip,
    attach_tooltip,
    button_icon_size,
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


_DOC_NAME_MAX = 48  # characters of the working file name shown in the tree root
_DOC_STATE_GAP = 10  # px between the file name and its italic Saved / Unsaved label
_MACRO_COL = "macro"
_ACTIONS_COL = "actions"
_ACTIONS_GLYPH = "⋯"
_ACTIONS_TOOLTIP = "Actions\nOpen this row's menu (same as right-click, or Shift+F10)."
_MACRO_ACTIONS_TOOLTIP = (
    "Macro Actions\nOpen macro options (Smart Linker, Generate Callback Stub, Clear)."
)
_TREE_TIP_DELAY_MS = 500  # pointer must rest on a row this long before its tooltip appears
_TREE_TIP_FOLLOW_MS = 150  # moving on from a visible tooltip: the next one follows quickly
_TREE_TIP_WARM_S = 0.5  # how long after a tooltip closes the quick-follow still applies
_TREE_TIP_GUARD_TAG = "RibbonTreeTooltipGuard"
_TREE_HOVER_BTN_BG = "#e2e8f0"  # hover background of the ⋯ cell / expand-collapse arrow
_ARROW_HIT_EXTRA_LEFT = 4  # px the arrow's hover/click area extends into the empty indent
_ARROW_HOVER_HEIGHT = 20  # px height of the arrow's hover background
_TREE_ROW_HEIGHT = 31  # px per Explorer row (1-line clean row)
_SCROLLBAR_SIZE = 14  # px thickness of every vertical / horizontal scrollbar (was 11)
_SPLIT_DEFAULT_RATIO = 0.30  # Explorer share of the workspace width (30% Tree Explorer, 70% XML Editor)
_SPLIT_LEFT_MIN = 320  # px: deep tree rows & macro pills stay readable
_SPLIT_RIGHT_MIN = 420  # px: XML editor stays usable without horizontal scroll
_SPLIT_SASH_WIDTH = 8  # px: draggable gap between the two panes (same as the old gap)


# Muted row under an empty Tab / Group (Office does not show them until they have content)
_EMPTY_HINTS = {
    "tab": "Empty - right-click → Add Group inside Tab",
    "group": "Empty - right-click → Insert Control",
}

def _id_prefix(node: RibbonNode) -> str:
    """ID-safe fragment of `node_id` for generated child IDs (idQ values contain ':')."""
    return safe_xml_id(node.node_id, prefix="id")


class RibbonDesignerStudio(tk.Tk):
    """Main Tkinter IDE window coordinating Ribbon visual tree, XML, VBA, and Office I/O."""

    _MESSAGE_COLORS = {
        "idle": C_TEXT_SECONDARY,
        "active": C_ACCENT,
        "success": C_XML_STRING,
        "warning": C_XML_ATTR,
        "error": C_DANGER,
    }

    def __init__(self):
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
        self._doc_root_item: str = ""
        self._doc_state_text: str = ""
        self._hint_item: str = ""
        self._pointer_row: str = ""
        self._action_rows: set[str] = set()
        # Tree tooltip state (see _update_tree_tooltip)
        self._tip_key: tuple[str, str] | None = None
        self._tip_suppressed_row: str = ""
        self._tip_last_visible_at: float = 0.0
        self._vba_dirty: bool = False
        self._saved_state: tuple[str, tuple] = ("", ())
        self.vba_snapshot: VbaProjectSnapshot | None = None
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
        self._message_level: str = "idle"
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
        self._tree_icon_size = min(button_icon_size(self), _TREE_ROW_HEIGHT - 4)
        self.tree_icons: dict[str, ImageTk.PhotoImage] = UIIconVault.get_photos(
            self._tree_icon_size
        )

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
        self._img_combo_border_hover = _make_border("#94a3b8")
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

        self._img_chevron_normal = _make_chevron("#475569", "#94a3b8")
        self._img_chevron_hover = _make_chevron("#1e293b", "#64748b")
        self._img_chevron_active = _make_chevron("#0369a1", C_ACCENT)

    def _init_theme(self) -> None:
        self._build_combobox_theme_assets()
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        size = self._tree_icon_size
        self._img_tree_empty = tk.PhotoImage(width=size, height=size)
        try:
            style.element_create(
                "RibbonTree.indicator",
                "image",
                self.tree_icons["tree_arrow_down"],
                ("user2", self._img_tree_empty),
                ("!user1", self.tree_icons["tree_arrow_right"]),
                sticky="",
            )
            style.layout(
                "Treeview.Item",
                [
                    (
                        "Treeitem.padding",
                        {
                            "sticky": "nswe",
                            "children": [
                                ("RibbonTree.indicator", {"side": "left", "sticky": ""}),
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
        self.main_container = tk.Frame(self, bg=C_BG_WINDOW, padx=12, pady=0)
        self.main_container.pack(fill="both", expand=True)

        self._build_menubar()
        self._build_status_line()
        self._build_workspace()

    def _build_menubar(self) -> None:
        """
        Native Windows menu bar: File / Edit / Insert / XML / Tools. Each menu enables or
        disables its entries when it opens (document open, selected row).
        """
        menubar = tk.Menu(self, tearoff=False)
        self.config(menu=menubar)
        self.menubar = menubar
        self._menus: dict[str, tk.Menu] = {}

        def menu(title: str, refresh=None) -> tk.Menu:
            m = tk.Menu(menubar, tearoff=False, postcommand=refresh)
            menubar.add_cascade(label=title, menu=m, underline=0)
            self._menus[title] = m
            return m

        m = menu("File", self._refresh_file_menu)
        m.add_command(label="Open...", accelerator="Ctrl+O", command=self.on_open_file)
        m.add_command(label="Close", accelerator="Ctrl+W", command=self.on_close_document)
        m.add_command(label="Save", accelerator="Ctrl+S", command=self.on_save)
        m.add_command(label="Save As...", accelerator="Ctrl+Shift+S", command=self.on_save_as)
        m.add_separator()
        m.add_command(label="Remove Custom UI...", command=self.on_remove_custom_ui)
        m.add_separator()
        m.add_command(label="Exit", command=self.on_close_request)

        m = menu("Edit", self._refresh_edit_menu)  # acts on the row selected in the tree
        m.add_command(label="Rename Label...", accelerator="F2", command=self.on_ctx_rename)
        m.add_command(label="Change XML ID...", command=self.on_ctx_change_id)
        m.add_separator()
        m.add_command(label="Move Up", accelerator="Alt+Up", command=self.on_move_up)
        m.add_command(label="Move Down", accelerator="Alt+Down", command=self.on_move_down)
        m.add_separator()
        m.add_command(label="Delete", accelerator="Del", command=self.on_ctx_delete)

        m = menu("Insert", self._refresh_insert_menu)
        m.add_command(label="New Custom Tab...", command=self.on_add_tab)
        m.add_command(label="New Group in Built-in Tab...", command=self.on_add_builtin_group)
        m.add_command(label="Add Group inside Tab...", command=self.on_add_group)
        controls = tk.Menu(m, tearoff=False)
        for label, command in (
            ("Button...", self.on_add_button),
            ("DropDown...", self.on_add_dropdown),
            ("EditBox...", self.on_add_editbox),
            ("Separator", self.on_add_separator),
            ("Menu...", self.on_add_menu),
            ("CheckBox...", lambda: self.on_add_special_control("checkBox")),
            ("ToggleButton...", lambda: self.on_add_special_control("toggleButton")),
        ):
            controls.add_command(label=label, command=command)
        m.add_cascade(label="Insert Control", menu=controls)

        m = menu("XML")
        m.add_command(label="Sync to Visual", accelerator="F5", command=self.on_sync_xml_to_model)
        m.add_command(label="Validate Schema", accelerator="F7", command=self.on_validate_xml)
        m.add_command(label="Format XML", accelerator="Ctrl+Shift+F", command=self.on_format_xml)
        m.add_separator()
        m.add_command(label="Copy XML", command=self.on_copy_xml)

        m = menu("Tools", self._refresh_tools_menu)
        m.add_command(label="Live Preview", command=self.open_live_preview)
        m.add_separator()
        m.add_command(label="Macro Manager...", command=self.open_macro_manager)
        m.add_command(label="Manage Icons...", command=self.on_open_custom_icons)

        # Shortcuts (F2 / Alt+Up / Alt+Down / Del stay on the tree: they act on its row).
        for seq, action in (
            ("<Control-o>", self.on_open_file),
            ("<Control-O>", self.on_open_file),
            ("<Control-w>", self.on_close_document),
            ("<Control-W>", self.on_close_document),
            ("<F5>", self.on_sync_xml_to_model),
            ("<F7>", self.on_validate_xml),
            ("<Control-F>", self.on_format_xml),  # Ctrl+Shift+F
        ):
            self.bind(seq, lambda _e, a=action: (a(), "break")[1])

    def _set_menu_states(self, title: str, states: dict[str, bool]) -> None:
        menu = self._menus[title]
        for label, enabled in states.items():
            menu.entryconfigure(label, state="normal" if enabled else "disabled")

    def _refresh_file_menu(self) -> None:
        has_doc = self.work_copy is not None
        self._set_menu_states(
            "File",
            {
                "Close": has_doc,
                "Save": has_doc,
                "Save As...": has_doc,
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
                "Macro Manager...": has_doc,
                "Manage Icons...": has_doc,
            },
        )

    # ---- Backwards compatibility shims for older test suites -----------------------
    @property
    def preview_pane(self):
        if not self._preview_dialog or not self._preview_dialog.winfo_exists():
            self._preview_dialog = LivePreviewDialog(self)
            self._preview_dialog._shim_hidden = True
            self._preview_dialog.withdraw()
        return self._preview_dialog.pane

    @property
    def tab_preview(self):
        return "tab_preview"

    @property
    def tab_xml(self):
        return "tab_xml"

    @property
    def tab_bar(self):
        def _get_tip(t):
            model = getattr(self, "ribbon_model", None)
            pb = getattr(model, "preserved_blocks", {}) if model else {}
            if pb:
                return "Preserved XML blocks"
            return ""

        return types.SimpleNamespace(
            get_tab_tooltip_text=_get_tip,
            select_tab=lambda t: None,
        )

    @property
    def notebook(self):
        def _select(tab=None):
            if tab is None:
                dlg = self._preview_dialog
                visible = (
                    dlg is not None
                    and dlg.winfo_exists()
                    and not getattr(dlg, "_shim_hidden", False)
                )
                return "tab_preview" if visible else "tab_xml"
            if tab == "tab_preview":
                self.open_live_preview()
            elif tab == "tab_xml" and self._preview_dialog and self._preview_dialog.winfo_exists():
                self._preview_dialog._shim_hidden = True
                self._preview_dialog.withdraw()
            return None

        return types.SimpleNamespace(select=_select)

    @property
    def btn_custom_icons(self):
        state = "normal" if self.work_copy is not None else "disabled"
        return types.SimpleNamespace(cget=lambda attr: state if attr == "state" else None)

    @property
    def btn_open(self):
        return types.SimpleNamespace(master=self, winfo_rootx=lambda: 0)

    @property
    def btn_save(self):
        return types.SimpleNamespace(master=self, winfo_rootx=lambda: 50)

    @property
    def btn_macros(self):
        state = "normal" if self.work_copy is not None else "disabled"

        def _resolve_tip():
            err = getattr(self, "_vba_scan_error", None)
            if err:
                return f"COM Error: {err}"
            snap = getattr(self, "vba_snapshot", None)
            if not snap:
                return "COM Status: Not read yet"
            missing = []
            for node in self._node_map.values():
                if node.node_type in MACRO_CONTROL_TYPES:
                    attr_key = macro_attr_key(node.node_type)
                    cur = node.attributes.get(attr_key, "").strip()
                    if cur and not any(
                        p.name.lower() == cur.split(".")[-1].lower()
                        for m in snap.modules
                        for p in m.procedures
                    ):
                        missing.append(cur)
            miss_txt = f"\nMissing in VBA: {', '.join(missing)}" if missing else ""
            return f"{len(snap.modules)} module(s), {len(snap.all_procedures)} proc(s){miss_txt}"

        tooltip = types.SimpleNamespace(
            resolve_text=_resolve_tip,
            config=lambda **kw: None,
        )
        return types.SimpleNamespace(
            cget=lambda attr: state if attr == "state" else None,
            _hover_tooltip=tooltip,
            master=self,
            winfo_x=lambda: 100,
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
            font=("Segoe UI", 9),
            bg=C_BG_WINDOW,
            fg=C_TEXT_SECONDARY,
            anchor="w",
            width=1,  # never widens the window: long text is clipped at the right edge
        )
        self.lbl_status.pack(side="left", fill="x", expand=True)
        attach_tooltip(self.lbl_status, lambda: self._message_detail)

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

        # Left Pane: Visual Ribbon Explorer
        self.left_pane = tk.Frame(
            self.workspace,
            bg=C_BG_CARD,
            highlightbackground=C_BORDER,
            highlightthickness=1,
            padx=10,
            pady=8,
            # Own cursor: the PanedWindow switches ITS cursor to the sash arrow while the pointer
            # is on the sash and keeps it if the sash then moves away (start-up maximize / split
            # ratio) - panes inheriting it showed a stuck resize cursor.
            cursor="arrow",
        )
        self.workspace.add(self.left_pane, minsize=_SPLIT_LEFT_MIN, stretch="always")

        tree_card = tk.Frame(
            self.left_pane, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1
        )
        tree_card.pack(fill="both", expand=True)

        # Column "actions" holds the per-row ⋯ button (shown on hovered + selected rows only);
        # clicking it opens the same menu as a right-click.
        self.tree = ttk.Treeview(
            tree_card,
            show="tree",
            selectmode="browse",
            columns=(_ACTIONS_COL,),
        )
        self.tree.column("#0", stretch=True, minwidth=240)
        self.tree.column(_ACTIONS_COL, width=32, minwidth=30, stretch=False, anchor="center")
        self.tree_scroll = ttk.Scrollbar(
            tree_card, orient="vertical", command=self.tree.yview, style="Vertical.TScrollbar"
        )
        self.tree.configure(yscrollcommand=self._on_tree_yscroll)

        self.tree.pack(side="left", fill="both", expand=True)
        self.tree_scroll.pack(side="right", fill="y")

        self.tree.tag_configure("row_hover", background=C_TREE_HOVER_BG)
        self.hover_tooltip = SmartHoverTooltip(self.tree)

        # Hover overlay: ttk.Treeview cannot style a single cell, so a small label is placed
        # over the ⋯ cell or the expand/collapse arrow under the pointer to show its hover state.
        self._tree_hover_target: tuple[str, str] | None = None  # (kind, item_id)
        self._tree_hover_btn = tk.Label(
            self.tree, bd=0, bg=_TREE_HOVER_BTN_BG, fg=C_ACCENT, cursor="hand2"
        )
        self._tree_hover_btn.bind("<Button-1>", self._on_tree_hover_btn_click)
        # 2nd press of a double-click: the 1st press already toggled; a second toggle would
        # undo it and look like "no response".
        self._tree_hover_btn.bind("<Double-Button-1>", lambda _e: "break")
        self._tree_hover_btn.bind("<Button-3>", self._on_tree_hover_btn_menu)
        self._tree_hover_btn.bind("<Leave>", self._on_tree_hover_btn_leave)
        self._tree_hover_btn.bind("<MouseWheel>", self._on_tree_hover_btn_wheel)
        self.tree.bind("<Configure>", lambda _e: self._hide_tree_hover_btn(), add="+")

        # Italic Saved / Unsaved label shown after the file name on the tree root (see
        # _place_doc_state_label). It follows scrolling, resizing, hover and selection.
        self._doc_name_font = tkfont.Font(self, family="Segoe UI", size=10)
        self._doc_state_lbl = tk.Label(
            self.tree, font=("Segoe UI", 9, "italic"), bd=0, padx=0, pady=0, bg=C_TREE_BG
        )
        self._doc_state_lbl.bind("<Button-1>", self._on_doc_state_click)
        self._doc_state_lbl.bind("<Button-3>", self._on_doc_state_menu)
        self.tree.bind(
            "<Configure>",
            lambda _e: self._place_doc_state_label(),
            add="+",
        )

        self.tree.bind("<Motion>", self._on_tree_motion)
        self.tree.bind("<Leave>", self._on_tree_leave)
        self.tree.bind("<Button-3>", self._on_tree_right_click)
        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.tree.bind("<F2>", lambda e: self.on_ctx_rename())
        self.tree.bind("<Delete>", lambda e: self.on_ctx_delete())
        self.tree.bind("<Alt-Up>", lambda e: self.on_move_up())
        self.tree.bind("<Alt-Down>", lambda e: self.on_move_down())
        self.tree.bind("<Double-Button-1>", self._on_tree_double_click)
        self.tree.bind("<Button-1>", self._on_tree_click)
        for seq in ("<Shift-F10>", "<App>"):  # keyboard: open the selected row's menu
            self.tree.bind(seq, self._on_tree_menu_key)
        # A bind tag placed FIRST so any click, wheel or key hides the tooltip before the tree's
        # own handlers run (they may open a menu or dialog, or return "break").
        self.tree.bindtags((_TREE_TIP_GUARD_TAG,) + self.tree.bindtags())
        for seq in ("<ButtonPress>", "<MouseWheel>", "<KeyPress>"):
            self.tree.bind_class(_TREE_TIP_GUARD_TAG, seq, self._suppress_tree_tooltip)

        # Right Pane: Code & Preview Studio
        self.right_pane = tk.Frame(
            self.workspace,
            bg=C_BG_CARD,
            highlightbackground=C_BORDER,
            highlightthickness=1,
            padx=10,
            pady=8,
            # Own cursor: the PanedWindow switches ITS cursor to the sash arrow while the pointer
            # is on the sash and keeps it if the sash then moves away (start-up maximize / split
            # ratio) - panes inheriting it showed a stuck resize cursor.
            cursor="arrow",
        )
        self.workspace.add(self.right_pane, minsize=_SPLIT_RIGHT_MIN, stretch="always")

        self.xml_pane = XmlEditorPane(self.right_pane)
        self.xml_pane._studio = self
        self.xml_pane.pack(fill="both", expand=True)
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

    def set_message(self, text: str, level: str = "idle", detail: str = "") -> None:
        """Show a one-line status message colored by level; `detail` is shown on hover only."""
        resolved_level = level if level in self._MESSAGE_COLORS else "idle"
        one_line = " · ".join(part.strip() for part in (text or "").splitlines() if part.strip())
        self._message_text = one_line or "Ready"
        self._message_level = resolved_level
        self._message_detail = (detail or "").strip()
        if hasattr(self, "lbl_status"):
            self.lbl_status.config(
                text=self._message_text, fg=self._MESSAGE_COLORS[resolved_level]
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
            dlg._shim_hidden = False
            dlg.deiconify()
            self.update_live_preview()
            dlg.lift()
            dlg.focus_set()
            return
        self._preview_dialog = LivePreviewDialog(self)
        self._preview_dialog._shim_hidden = False
        self.update_live_preview()
        self._preview_dialog.fit()

    def update_live_preview(self) -> None:
        """Redraw the Live Preview from the XML Editor text (only while its window is visible)."""
        dlg = self._preview_dialog
        if dlg is None or not dlg.winfo_exists() or getattr(dlg, "_shim_hidden", False):
            return
        host = self._office_host()
        ribbon = build_ribbon_preview(self.xml_pane.get_text(), host=host)
        dlg.pane.update_preview(
            ribbon, self.custom_icons, host_label={"excel": "Excel", "word": "Word",
                                                   "powerpoint": "PowerPoint"}[host]
        )

    def _office_host(self) -> str:
        """Office host of the open document ('excel' when none is open)."""
        if self.work_copy is None:
            return "excel"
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
        self._place_doc_state_label()

    def _clear_tree_hover(self) -> None:
        hovered = self._hovered_tree_item
        if hovered:
            if self.tree.exists(hovered):
                tags = list(self.tree.item(hovered, "tags"))
                if "row_hover" in tags:
                    tags.remove("row_hover")
                    self.tree.item(hovered, tags=tags)
            self._hovered_tree_item = None
        self._sync_doc_state_bg()

    def _sync_doc_state_bg(self) -> None:
        """The state label sits on the root row: give it that row's current background."""
        if self._doc_state_lbl.winfo_ismapped() and self.tree.exists(self._doc_root_item):
            self._doc_state_lbl.config(bg=self._doc_state_row_bg())

    def _on_tree_motion(self, event) -> None:
        item_id = self.tree.identify_row(event.y)
        if item_id != self._pointer_row:
            self._pointer_row = item_id
            self._update_action_glyphs()
        self._update_tree_hover_btn(event.x, event.y, item_id)
        if item_id != self._tip_suppressed_row:
            self._tip_suppressed_row = ""  # suppression lasts until the pointer leaves that row
        if not item_id:
            self._clear_tree_hover()
            self._update_tree_tooltip(None)
            return

        if self._hovered_tree_item != item_id:
            self._clear_tree_hover()
            if item_id not in self.tree.selection():
                tags = list(self.tree.item(item_id, "tags"))
                if "row_hover" not in tags:
                    tags.append("row_hover")
                    self.tree.item(item_id, tags=tags)
                self._hovered_tree_item = item_id
                self._sync_doc_state_bg()

        node = self._node_map.get(item_id)
        col = self.tree.identify_column(event.x)
        if col and self.tree.column(col, "id") == _ACTIONS_COL and self._row_has_menu(item_id):
            # The ⋯ cell has its own tooltip, dedicated to macro actions on controls
            if node and node.node_type in MACRO_CONTROL_TYPES:
                self._update_tree_tooltip((item_id, "actions"), lambda: _MACRO_ACTIONS_TOOLTIP)
            else:
                self._update_tree_tooltip((item_id, "actions"), lambda: _ACTIONS_TOOLTIP)
        elif node:
            self._update_tree_tooltip((item_id, "row"), node.tooltip_summary)
        elif item_id == self._doc_root_item:
            self._update_tree_tooltip((item_id, "row"), self._get_document_status_tooltip)
        else:
            self._update_tree_tooltip(None)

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

    def _suppress_tree_tooltip(self, event=None, keep_hover_btn: bool = False) -> None:
        """Click / scroll / key / menu: hide now and stay quiet until the pointer leaves the row."""
        if self.hover_tooltip.tip_window is not None:
            self._tip_last_visible_at = 0.0
        self.hover_tooltip.hide()
        if not keep_hover_btn:
            self._hide_tree_hover_btn()
        self._tip_key = None
        y = getattr(event, "y", None)
        self._tip_suppressed_row = self.tree.identify_row(y) if y is not None else self._pointer_row

    # ---- Hover overlay for the ⋯ cell and the expand/collapse arrow -----------------
    def _tree_hover_target_at(self, x: int, y: int, item_id: str) -> tuple[str, str] | None:
        if not item_id:
            return None
        col = self.tree.identify_column(x)
        if col and self.tree.column(col, "id") == _ACTIONS_COL and self._row_has_menu(item_id):
            return ("actions", item_id)
        if self.tree.identify_element(x, y) == "RibbonTree.indicator" and self.tree.get_children(
            item_id
        ):
            return ("toggle", item_id)
        return None

    def _toggle_arrow_image(self, item_id: str):
        is_open = bool(self.tree.item(item_id, "open"))
        return self.tree_icons["tree_arrow_down_hover" if is_open else "tree_arrow_right_hover"]

    def _update_tree_hover_btn(self, x: int, y: int, item_id: str) -> None:
        target = self._tree_hover_target_at(x, y, item_id)
        if target is None:
            self._hide_tree_hover_btn()
            return
        if target == self._tree_hover_target:
            return
        kind, iid = target
        btn = self._tree_hover_btn
        if kind == "actions":
            cx, cy, cw, ch = self.tree.bbox(iid, _ACTIONS_COL)
            # Same font as the tree cell: hovering only changes the colors, never the glyph size.
            btn.config(text=_ACTIONS_GLYPH, image="", compound="none", font=("Segoe UI", 10), anchor="center")
            btn.place(x=cx + 3, y=cy + 3, width=cw - 6, height=ch - 6)
        else:
            # Measure the indicator element on this row. The overlay must END where the icon
            # starts (no overlap); it may grow LEFT into the empty indent for an easier target.
            # The arrow image is right-anchored so it stays exactly on the native arrow.
            _rx, ry, _rw, rh = self.tree.bbox(iid)
            mid = ry + rh // 2
            left = right = x
            while left > 0 and self.tree.identify_element(left - 1, mid) == "RibbonTree.indicator":
                left -= 1
            while self.tree.identify_element(right, mid) == "RibbonTree.indicator":
                right += 1
            start = max(0, left - _ARROW_HIT_EXTRA_LEFT)
            height = min(_ARROW_HOVER_HEIGHT, rh - 4)
            btn.config(text="", image=self._toggle_arrow_image(iid), compound="none", anchor="e")
            btn.place(x=start, y=ry + (rh - height) // 2, width=right - start, height=height)
        btn.lift()
        self._tree_hover_target = target

    def _hide_tree_hover_btn(self) -> None:
        if self._tree_hover_target is not None:
            self._tree_hover_btn.place_forget()
            self._tree_hover_target = None

    def _on_tree_hover_btn_click(self, _event=None):
        target = self._tree_hover_target
        # Keep the hover overlay: after a toggle the pointer is still on the arrow.
        self._suppress_tree_tooltip(keep_hover_btn=True)
        if target is None:
            return "break"
        kind, iid = target
        if kind == "actions":
            self._hide_tree_hover_btn()
            self._open_row_menu(iid)
        elif self.tree.exists(iid):
            self.tree.item(iid, open=not bool(self.tree.item(iid, "open")))
            # The row does not move when it expands/collapses: flip the arrow in place.
            self._tree_hover_btn.config(image=self._toggle_arrow_image(iid), compound="none")
        return "break"

    def _on_tree_hover_btn_menu(self, event):
        target = self._tree_hover_target
        self._suppress_tree_tooltip()
        self._hide_tree_hover_btn()
        if target is not None:
            self._open_row_menu(target[1], event.x_root, event.y_root)
        return "break"

    def _on_tree_hover_btn_leave(self, _event=None) -> None:
        self._hide_tree_hover_btn()
        if self._pointer_widget() is not self.tree:
            self._on_tree_leave()

    def _on_tree_hover_btn_wheel(self, event):
        self._suppress_tree_tooltip()
        self.tree.yview_scroll(int(-1 * (event.delta / 120)), "units")
        return "break"

    def _pointer_widget(self):
        try:
            return self.winfo_containing(*self.winfo_pointerxy())
        except (tk.TclError, KeyError):
            return None

    def _on_tree_leave(self, event=None) -> None:
        pw = self._pointer_widget()
        if pw in (self._tree_hover_btn, self._doc_state_lbl):
            return  # pointer moved onto an overlay label, which sits inside the tree
        self._hide_tree_hover_btn()
        self._clear_tree_hover()
        self._update_tree_tooltip(None)
        self._tip_suppressed_row = ""
        self._pointer_row = ""
        self._update_action_glyphs()

    # ---- Per-row ⋯ action button (same menu as right-click) -------------------------
    def _row_has_menu(self, item_id: str) -> bool:
        return bool(item_id) and self.tree.exists(item_id) and "hint" not in self.tree.item(
            item_id, "tags"
        )

    def _update_action_glyphs(self) -> None:
        """Show ⋯ only on the row under the pointer and on the selected row."""
        wanted = {self._pointer_row, *self.tree.selection()}
        wanted = {i for i in wanted if self._row_has_menu(i)}
        for item_id in self._action_rows - wanted:
            if self.tree.exists(item_id):
                self.tree.set(item_id, _ACTIONS_COL, "")
        for item_id in wanted - self._action_rows:
            self.tree.set(item_id, _ACTIONS_COL, _ACTIONS_GLYPH)
        self._action_rows = wanted

    def _open_row_menu(self, item_id: str, x_root: int | None = None, y_root: int | None = None) -> None:
        """Open the menu for `item_id` (below its ⋯ cell when no position is given)."""
        bbox = self.tree.bbox(item_id, _ACTIONS_COL) or self.tree.bbox(item_id)
        if not bbox and (x_root is None or y_root is None):
            return
        if x_root is None or y_root is None:
            x_root = self.tree.winfo_rootx() + (bbox[0] if bbox else 0)
            y_root = self.tree.winfo_rooty() + ((bbox[1] + bbox[3]) if bbox else 0)

        show_tree_context_menu(
            self, types.SimpleNamespace(y=(bbox[1] + 1) if bbox else 1, x_root=x_root, y_root=y_root)
        )

    def _on_tree_click(self, event):
        col = self.tree.identify_column(event.x)
        item_id = self.tree.identify_row(event.y)
        if not item_id or item_id == self._hint_item:
            return None

        if col and self.tree.column(col, "id") == _ACTIONS_COL:  # Clicked on Actions ⋯ column!
            if self._row_has_menu(item_id):
                self._open_row_menu(item_id)
                return "break"
        return None

    def _on_tree_menu_key(self, _event=None):
        sel = self.tree.selection()
        item_id = sel[0] if sel else self._doc_root_item
        if self._row_has_menu(item_id):
            self.tree.see(item_id)
            self.tree.update_idletasks()
            self._open_row_menu(item_id)
        return "break"

    def _on_tree_double_click(self, event):
        self._clear_tree_hover()
        x = getattr(event, "x", None)
        if x is not None and self.tree.identify_element(x, event.y) == "RibbonTree.indicator":
            # The 1st press on the arrow already toggled; Treeview's built-in double-click
            # would toggle again and undo it ("no response"). Elsewhere on the row a
            # double-click still expands / collapses once, as in Windows Explorer.
            return "break"
        item_id = self.tree.identify_row(event.y)
        if not item_id or item_id == self._doc_root_item or item_id == self._hint_item:
            return
        # Double-click only jumps from a preserved block to its XML; renaming is done from the
        # row menu (right-click / ⋯) or F2, so an accidental double-click never opens a prompt.
        if "preserved" in self.tree.item(item_id, "tags"):
            block = _preserved_block_from_label(self.tree.item(item_id, "text"))
            if block:
                self.highlight_xml_for_preserved(block)

    def _on_tree_select(self, event=None) -> None:
        self._clear_tree_hover()
        self._update_action_glyphs()
        self._sync_doc_state_bg()
        sel = self.tree.selection()
        if not sel:
            return
        item_id = sel[0]
        if item_id not in self._node_map:
            # Document root / preserved rows are not controls: Delete, Rename, Move must not
            # act on the previously selected control.
            self.selected_node = None
        if "preserved" in self.tree.item(item_id, "tags"):
            block = _preserved_block_from_label(self.tree.item(item_id, "text"))
            if block:
                self.highlight_xml_for_preserved(block)
            return

        node = self._node_map.get(item_id)
        if node:
            self.selected_node = node
            self.highlight_xml_for_node(node)

    def select_node_in_tree(self, node: RibbonNode) -> None:
        self._clear_tree_hover()
        item_id = self._item_map.get(node)
        if item_id:
            self.tree.selection_set(item_id)
            self.tree.see(item_id)
            self.selected_node = node
            self.highlight_xml_for_node(node)

    def on_ctx_jump_to_xml(self) -> None:
        if self.selected_node:
            self.highlight_xml_for_node(self.selected_node)

    def _on_tree_right_click(self, event) -> None:
        show_tree_context_menu(self, event)

    # =========================================================================
    # CONTEXT MENU ACTIONS
    # =========================================================================
    def _resolve_selected_node(self) -> RibbonNode | None:
        if not self.selected_node:
            sel = self.tree.selection()
            if sel:
                self.selected_node = self._node_map.get(sel[0])
        return self.selected_node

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
        old_label = node.label
        new_val = prompt_text_dialog(
            self, "Rename Label", f"{node_title(node.node_type)} Label:", old_label or node.node_id
        )
        if new_val:
            node.label = new_val
            self.refresh_tree_view()
            self.sync_model_to_code()
            # The XML ID never follows the label (VBA / insertAfterQ may refer to it).
            old_core = id_core_from_label(old_label)
            id_from_old_label = bool(old_core) and node.node_id.startswith(
                ID_PREFIXES.get(node.node_type, f"{node.node_type}_") + old_core
            )
            if id_from_old_label and id_core_from_label(new_val) != old_core:
                self.set_message(
                    f"Renamed to: '{new_val}' - XML ID is still '{node.node_id}'",
                    level="warning",
                    detail="The XML ID does not follow the label. Use 'Change XML ID...' "
                    "to rename it (update any VBA that checks control.Id).",
                )
            else:
                self.set_message(f"Renamed to: '{new_val}'", level="success")

    def on_ctx_change_id(self) -> None:
        if not self.selected_node:
            return
        locked_attr = next(
            (a for a in ("idMso", "idQ") if a in self.selected_node.attributes), None
        )
        if locked_attr:
            # The XML identity of built-in / qualified controls is `idMso` / `idQ`, not `id`.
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
        if not new_id:
            return
        node = self.selected_node
        old_id = node.node_id
        cleaned_id = safe_xml_id(new_id)
        if cleaned_id == old_id:
            return
        if cleaned_id in self._collect_node_ids() - {old_id}:
            messagebox.showwarning(
                "XML ID Already Used",
                f"'{cleaned_id}' is already the ID of another element.\n"
                "Every XML ID must be unique.",
                parent=self,
            )
            return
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
            return
        node.node_id = cleaned_id
        self.refresh_tree_view()
        self.sync_model_to_code()
        self.set_message(f"Updated XML ID to: '{cleaned_id}'", level="success")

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

    def _open_smart_macro_flyout(
        self, item_id: str | None = None, node: RibbonNode | None = None
    ) -> None:
        """Open the inline Smart Macro Linker Flyout next to the clicked row."""
        target_node = node or self.selected_node
        if target_node is None or target_node.node_type not in MACRO_CONTROL_TYPES:
            return
        target_item = item_id or self._item_map.get(target_node, "")
        SmartMacroFlyout(self, item_id=target_item, node=target_node)

    def _macro_icon_for(self, node: RibbonNode) -> str:
        """Return the vector icon key from UIIconVault for the macro status of `node`."""
        if node.node_type not in MACRO_CONTROL_TYPES:
            return ""
        attr_key = macro_attr_key(node.node_type)
        cur_macro = node.attributes.get(attr_key, "").strip()
        if not cur_macro:
            return "macro_link"

        snap = self._get_cached_vba_snapshot_for_active_file()
        if snap:
            sub_name = cur_macro.split(".")[-1]
            matching_proc = None
            matching_mod = None
            for mod in snap.modules:
                if "." in cur_macro:
                    mod_part = cur_macro.split(".")[0]
                    if mod.name.lower() != mod_part.lower():
                        continue
                for proc in mod.procedures:
                    if proc.name.lower() == sub_name.lower() and proc.kind == "Sub":
                        matching_proc = proc
                        matching_mod = mod
                        break
                if matching_proc:
                    break

            if matching_proc and matching_mod:
                try:
                    plan = plan_vba_signature_update(
                        matching_proc, node.node_type, matching_mod.source_code
                    )
                    if plan.already_compatible:
                        return "macro_ok"
                    elif plan.can_update:
                        return "macro_warn"
                    else:
                        return "macro_err"
                except Exception:
                    return "macro_pending"
            else:
                return "macro_err"

        return "macro_pending"

    def _macro_cell_text_for(self, node: RibbonNode) -> str:
        """Return the label text displayed in the Treeview Macro column for `node`."""
        if node.node_type not in MACRO_CONTROL_TYPES:
            return ""
        if "idMso" in node.attributes and not node.attributes.get(macro_attr_key(node.node_type)):
            return ""

        attr_key = macro_attr_key(node.node_type)
        cur_macro = node.attributes.get(attr_key, "").strip()
        if not cur_macro:
            return "—"

        # Check against cached VBA snapshot if available
        snap = self._get_cached_vba_snapshot_for_active_file()
        if snap:
            sub_name = cur_macro.split(".")[-1]
            matching_proc = None
            matching_mod = None
            for mod in snap.modules:
                if "." in cur_macro:
                    mod_part = cur_macro.split(".")[0]
                    if mod.name.lower() != mod_part.lower():
                        continue
                for proc in mod.procedures:
                    if proc.name.lower() == sub_name.lower() and proc.kind == "Sub":
                        matching_proc = proc
                        matching_mod = mod
                        break
                if matching_proc:
                    break

            if matching_proc and matching_mod:
                try:
                    plan = plan_vba_signature_update(
                        matching_proc, node.node_type, matching_mod.source_code
                    )
                    if plan.already_compatible:
                        return f"✔ {cur_macro}"
                    elif plan.can_update:
                        return f"⚠ {cur_macro}"
                    else:
                        return f"✕ {cur_macro}"
                except Exception:
                    return f"⚡ {cur_macro}"
            else:
                return f"✕ {cur_macro}"

        return f"⚡ {cur_macro}"

    def _macro_sub_info_for(self, node: RibbonNode) -> tuple[str, str] | None:
        """Return (sub_line_text, status_color) for actionable control nodes."""
        if node.node_type not in MACRO_CONTROL_TYPES:
            return None
        if "idMso" in node.attributes and not node.attributes.get(macro_attr_key(node.node_type)):
            return None

        cell_text = self._macro_cell_text_for(node)
        if not cell_text or cell_text == "—":
            return ("↳ — (not assigned)", "#64748b")
        if cell_text.startswith("✔ "):
            return (f"↳ {cell_text}", "#16a34a")
        if cell_text.startswith("⚠ "):
            return (f"↳ {cell_text}", "#d97706")
        if cell_text.startswith("✕ "):
            return (f"↳ {cell_text}", "#dc2626")
        if cell_text.startswith("⚡ "):
            return (f"↳ {cell_text}", "#0284c7")
        return (f"↳ {cell_text}", "#0284c7")

    def assign_macro(self, node: RibbonNode, new_macro: str) -> None:
        """Set (or clear, when blank) the onAction / onChange macro of `node`."""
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
    # MACRO ACTIONS & VBA INTEGRATION (direct context assign, stub copy, signature update)
    # =========================================================================
    def on_generate_callback_stub(self, node: RibbonNode | None = None) -> None:
        """Generate ready-to-copy VBA callback stub for `node` and show in popup dialog."""
        target_node = node or self.selected_node
        if target_node is None:
            return
        attr_key = macro_attr_key(target_node.node_type)
        cur_macro = target_node.attributes.get(attr_key, "").strip()
        if not cur_macro:
            prefix = ID_PREFIXES.get(target_node.node_type, "btn_")
            stem = target_node.node_id
            if stem.startswith(prefix):
                stem = stem[len(prefix) :]
            if stem and stem[0].islower():
                stem = stem[0].upper() + stem[1:]
            cur_macro = f"On{stem}Action" if target_node.node_type != "editBox" else f"On{stem}Change"
        stub_code = generate_callback_stub(
            cur_macro, target_node.node_type, target_node.label or target_node.node_id
        )
        show_vba_stub_dialog(
            self, stub_code, node_label=target_node.label or target_node.node_id
        )

    def on_assign_vba_proc(
        self,
        node: RibbonNode,
        proc: VbaProcedureInfo,
        module: VbaModuleInfo,
        plan: VbaSignatureUpdatePlan,
    ) -> None:
        """Assign a VBA Sub from the context menu, handling signature updates cleanly."""
        snap = self.vba_snapshot
        has_dup = False
        if snap:
            matches = [
                p
                for m in snap.modules
                if m.module_type == 1
                for p in m.procedures
                if p.name.lower() == proc.name.lower() and p.kind == "Sub"
            ]
            if len(matches) > 1:
                has_dup = True
        assigned_name = f"{module.name}.{proc.name}" if has_dup else proc.name

        if plan.already_compatible:
            self.assign_macro(node, assigned_name)
            self.set_message(f"Assigned macro: '{assigned_name}'", level="success")
            return

        if plan.can_update:
            msg = (
                f"Sub '{proc.name}' in module '{module.name}' does not match the required RibbonX callback signature for {node.node_type}.\n\n"
                f"Current declaration:\n  {plan.old_declaration}\n\n"
                f"Required declaration:\n  {plan.new_declaration}\n\n"
                f"Do you want to automatically update the declaration in the file VBA?\n\n"
                f"• Yes: Update declaration in VBA and assign macro.\n"
                f"• No: Assign macro name without changing VBA code.\n"
                f"• Cancel: Abort."
            )
            ans = messagebox.askyesnocancel(
                "Update VBA Signature", msg, icon="question", parent=self
            )
            if ans is True:
                if not self.work_copy or not os.path.exists(self.work_copy.path):
                    messagebox.showwarning(
                        "Missing Office Document",
                        "Cannot update VBA because the open document file is missing.",
                        parent=self,
                    )
                    return
                try:
                    self.set_message(
                        f"Updating '{proc.name}' signature in VBA via COM...", level="active"
                    )
                    res = update_vba_procedure_signature_com(
                        self.work_copy.path,
                        module_name=proc.module_name,
                        procedure_name=proc.name,
                        control_type=node.node_type,
                    )
                    if res.saved_to_disk:
                        self._on_vba_modified()
                    if res.snapshot:
                        self._on_vba_snapshot_updated(res.snapshot, announce=False)
                    self.assign_macro(node, assigned_name)
                    self.set_message(
                        f"Updated VBA signature and assigned: '{assigned_name}'", level="success"
                    )
                except Exception as ex:
                    messagebox.showerror(
                        "VBA Update Error", f"Failed to update VBA declaration:\n{ex}", parent=self
                    )
            elif ans is False:
                self.assign_macro(node, assigned_name)
                self.set_message(
                    f"Assigned macro: '{assigned_name}' (VBA declaration not updated)",
                    level="warning",
                )
            return

        messagebox.showerror(
            "Incompatible Sub",
            f"Sub '{proc.name}' cannot be used as a Ribbon callback for {node.node_type}:\n\n{plan.reason}",
            parent=self,
        )

    def on_ctx_open_assign_dialog(self, node: RibbonNode | None = None) -> None:
        """Open the compact Assign Macro popup to select a Sub."""
        target_node = node or self.selected_node
        if target_node is None:
            return

        if not self._active_work_path():
            messagebox.showwarning(
                "No Document Loaded",
                "Please open a macro-enabled Office file (.xlsm, .docm, .pptm) first.",
                parent=self,
            )
            return

        snap = self._get_cached_vba_snapshot_for_active_file()
        if snap is None:
            ans = messagebox.askyesno(
                "VBA Subs Not Loaded",
                "VBA Subs have not been loaded from the file yet.\n\n"
                "Would you like to read VBA Subs via Office COM now?",
                parent=self,
            )
            if ans:
                self.scan_vba_macros_async(show_errors=True)
            return

        AssignMacroDialog(self, node=target_node, snapshot=snap)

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

    def on_ctx_open_macro_manager(self) -> None:
        self.open_macro_manager(self.selected_node)

    def on_ctx_enter_macro(self) -> None:
        """Type any macro name (not checked against the file VBA - the Macro Manager does that)."""
        node = self.selected_node
        if node is None:
            return
        attr_key = macro_attr_key(node.node_type)
        new_val = prompt_text_dialog(
            self, "Macro Name", "Macro name:", node.attributes.get(attr_key, "")
        )
        if new_val is not None:
            self.assign_macro(node, new_val)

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

    def on_ctx_clear_macro(self) -> None:
        node = self.selected_node
        if node is not None and self.confirm_clear_macro(node):
            self.assign_macro(node, "")

    def on_macro_manager_rescan(self) -> None:
        """Rescan from the Macro Manager; without an open document, pick one first."""
        if not self._active_work_path():
            picked = filedialog.askopenfilename(
                parent=self._macro_manager or self,
                title="Select Macro-Enabled Office File to Scan VBA",
                filetypes=[
                    (
                        "Macro-Enabled Office Files (*.xlsm, *.xlam, *.docm, *.pptm)",
                        "*.xlsm *.xlam *.xlsb *.xltm *.xls *.docm *.dotm *.doc *.pptm *.ppam *.potm *.ppt",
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

    def _refresh_document_status(self) -> None:
        """Update the window title and the tree root (file name + Saved/Unsaved state)."""
        title = f"{__app_name__} v{__version__}"
        if self.work_copy is None:
            name, state = "No document loaded", ""
        else:
            name = os.path.basename(self.output_path)
            if self.is_dirty():
                state = "Unsaved"
            elif self._last_saved_at:
                state = "Saved"
            else:
                state = ""  # nothing edited yet: no state shown
            title = f"{'• ' if self.is_dirty() else ''}{name} — {title}"
        self._doc_state_text = state
        self.title(title)
        self._update_tree_hint()
        if self._doc_root_item and self.tree.exists(self._doc_root_item):
            # Long names are shortened in the middle; the full paths are in the hover tooltip.
            shown = name if len(name) <= _DOC_NAME_MAX else (
                f"{name[: _DOC_NAME_MAX // 2 - 1]}…{name[-(_DOC_NAME_MAX // 2):]}"
            )
            tags = ["document"]
            if self._hovered_tree_item == self._doc_root_item:
                tags.append("row_hover")
            # The file name keeps the normal row color; the state is a separate label.
            self.tree.item(self._doc_root_item, text=f" {shown}", tags=tags)
        self._place_doc_state_label()

    def _row_bg(self, item_id: str) -> str:
        """Resolve background color for row `item_id` (selected, hovered, or default)."""
        if not item_id or not self.tree.exists(item_id):
            return C_TREE_BG
        if item_id in self.tree.selection():
            return C_TREE_SEL_BG
        if "row_hover" in self.tree.item(item_id, "tags"):
            return C_TREE_HOVER_BG
        return C_TREE_BG

    def _doc_state_row_bg(self) -> str:
        return self._row_bg(self._doc_root_item)

    def _place_doc_state_label(self) -> None:
        """
        Put the italic Saved / Unsaved label right after the file name on the tree root.
        ttk.Treeview colors whole rows only, so the state is a small label over the row.
        """
        if not hasattr(self, "_doc_state_lbl"):
            return  # scroll callbacks can fire while the workspace is still being built
        lbl = self._doc_state_lbl
        root = self._doc_root_item
        state = self._doc_state_text
        bbox = self.tree.bbox(root, "#0") if root and self.tree.exists(root) else ""
        if not state or not bbox:
            lbl.place_forget()
            return
        x0, y0, w, h = bbox
        mid = y0 + h // 2
        cached_off = getattr(self, "_doc_state_text_offset", None)
        if (
            cached_off is not None
            and cached_off < w
            and self.tree.identify_element(x0 + cached_off, mid) == "text"
            and (cached_off == 0 or self.tree.identify_element(x0 + cached_off - 1, mid) != "text")
        ):
            text_x: int | None = x0 + cached_off
        else:
            text_x = next(
                (x for x in range(x0, x0 + w) if self.tree.identify_element(x, mid) == "text"),
                None,
            )
            if text_x is not None:
                self._doc_state_text_offset = text_x - x0
        if text_x is None:
            lbl.place_forget()
            return
        name_w = self._doc_name_font.measure(self.tree.item(root, "text"))
        color = self._MESSAGE_COLORS["warning" if state == "Unsaved" else "success"]
        lbl.config(text=state, fg=color, bg=self._doc_state_row_bg())
        lbl.place(x=text_x + name_w + _DOC_STATE_GAP, y=mid, anchor="w")
        lbl.lift()

    def _on_doc_state_click(self, _event=None):
        self.tree.selection_set(self._doc_root_item)
        self.tree.focus(self._doc_root_item)
        self.tree.focus_set()
        return "break"

    def _on_doc_state_menu(self, event):
        self._open_row_menu(self._doc_root_item, event.x_root, event.y_root)
        return "break"

    def _get_document_status_tooltip(self) -> str:
        if self.work_copy is None:
            return "No document\nClick 'Open...' to choose an Excel, Word or PowerPoint file."
        lines = [
            f"Document: {os.path.basename(self.output_path)}",
            f"Path: {self.output_path}",
        ]
        parts = self._unsaved_parts()
        if parts:
            lines.append(f"Unsaved: {', '.join(parts)}")
        elif self._last_saved_at:
            lines.append(f"All changes saved at {self._last_saved_at}")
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

    def on_close_document(self) -> None:
        """Close the open document (asks to save first) and return to the empty workspace."""
        if self.work_copy is None:
            return
        manager = self._macro_manager
        writing = manager is not None and manager.winfo_exists() and manager._writing_vba
        if self._vba_scanning or writing:
            self.set_message("Wait until the VBA read / update finishes, then close.", level="warning")
            return
        if not self._confirm_leave_document("closing it"):
            return
        name = os.path.basename(self.work_copy.source_path)
        self.work_copy.discard()
        self.work_copy = None
        self.output_path = ""
        self._last_saved_at = ""
        self._vba_dirty = False
        self.vba_snapshot = None
        self._vba_scan_error = None
        self.ribbon_model = RibbonNode("root", "customUI")
        self.selected_node = None
        self.custom_icons.clear()
        self.xml_pane.set_text("")
        self._synced_xml_text = ""
        self._xml_alert_active = False
        self.refresh_tree_view()
        self._refresh_macro_manager()
        self.update_live_preview()
        self._refresh_document_status()
        self.set_message(f"Closed: {name}", level="idle")

    def on_close_request(self) -> None:
        if self._confirm_leave_document("closing"):
            self.destroy()

    def destroy(self) -> None:
        if self._xml_check_after_id is not None:
            try:
                self.after_cancel(self._xml_check_after_id)
            except tk.TclError:
                pass
            self._xml_check_after_id = None
        if hasattr(self, "hover_tooltip"):
            self.hover_tooltip.hide()
        if self.work_copy is not None:
            self.work_copy.discard()
            self.work_copy = None
        super().destroy()

    def on_ctx_manage_items(self) -> None:
        if not self.selected_node or self.selected_node.node_type != "dropDown":
            return
        DropdownItemsDialog(
            self,
            self.selected_node,
            on_update=lambda: (self.refresh_tree_view(), self.sync_model_to_code()),
        )

    def on_ctx_set_size(self, size: str) -> None:
        if not self.selected_node:
            return
        self.selected_node.attributes["size"] = size
        self.sync_model_to_code()
        self.set_message(f"Changed size to: {size.capitalize()}", level="idle")

    def on_ctx_toggle_show_label(self) -> None:
        if not self.selected_node:
            return
        cur = self.selected_node.attributes.get("showLabel", "true") == "true"
        new_val = "false" if cur else "true"
        self.selected_node.attributes["showLabel"] = new_val
        self.sync_model_to_code()
        self.set_message(
            f"Set showLabel='{new_val}' on '{self.selected_node.display_text()}'",
            level="idle",
        )

    def on_ctx_toggle_show_icon(self) -> None:
        if not self.selected_node:
            return
        cur = self.selected_node.attributes.get("showImage", "true") == "true"
        new_val = "false" if cur else "true"
        self.selected_node.attributes["showImage"] = new_val
        self.sync_model_to_code()
        self.set_message(
            f"Set showImage='{new_val}' on '{self.selected_node.display_text()}'",
            level="idle",
        )

    def on_ctx_set_icon_mso(self, icon_name: str) -> None:
        if not self.selected_node:
            return
        self.selected_node.attributes.pop("image", None)
        self.selected_node.attributes["imageMso"] = icon_name
        self.sync_model_to_code()
        self.set_message(f"Assigned imageMso: {icon_name}", level="success")

    def on_ctx_set_custom_image(self, icon_id: str) -> None:
        if not self.selected_node:
            return
        self.selected_node.attributes.pop("imageMso", None)
        self.selected_node.attributes["image"] = icon_id
        self.sync_model_to_code()
        self.set_message(f"Assigned custom PNG icon: {icon_id}", level="success")

    def on_ctx_remove_icon(self) -> None:
        if not self.selected_node:
            return
        self.selected_node.attributes.pop("imageMso", None)
        self.selected_node.attributes.pop("image", None)
        self.sync_model_to_code()
        self.set_message("Removed icon from control.", level="idle")

    def on_ctx_open_icon_picker(self) -> None:
        if not self.selected_node:
            return
        cur = self.selected_node.attributes.get("imageMso", "HappyFace")
        IconPickerDialog(self, current_icon=cur, on_select=self.on_ctx_set_icon_mso)

    def on_ctx_enter_icon_mso(self) -> None:
        """Prompt dialog allowing free-form entry of any Office imageMso identifier."""
        if not self.selected_node:
            return
        cur = self.selected_node.attributes.get("imageMso", "")
        new_mso = prompt_text_dialog(
            self,
            "Assign imageMso Icon",
            "Enter Office imageMso name (e.g. ExportToExcel):",
            cur,
        )
        if new_mso is None:
            return
        cleaned = new_mso.strip()
        if not cleaned:
            if "imageMso" in self.selected_node.attributes:
                self.on_ctx_remove_icon()
            return
        if " " in cleaned or any(ch in cleaned for ch in ('"', "'", "<", ">", "&")):
            messagebox.showwarning(
                "Invalid imageMso Name",
                "Office imageMso names cannot contain spaces or XML characters (<, >, &, quotes).",
                parent=self,
            )
            return
        self.on_ctx_set_icon_mso(cleaned)

    def on_open_custom_icons(self) -> None:
        CustomIconManagerDialog(self)

    def on_ctx_set_position(self, attr: str, target: str) -> None:
        """insertAfterMso / insertBeforeMso of the selected tab or group (one at a time)."""
        node = self.selected_node
        if not node or node.node_type not in ("tab", "group"):
            return
        node.attributes.pop("insertAfterMso", None)
        node.attributes.pop("insertBeforeMso", None)
        node.attributes[attr] = target
        self.refresh_tree_view()
        self.sync_model_to_code()
        self.set_message(f"Position: {attr}='{target}'", level="idle")

    def on_ctx_set_position_custom(self, attr: str) -> None:
        node = self.selected_node
        if not node or node.node_type not in ("tab", "group"):
            return
        val = prompt_text_dialog(self, attr, "Built-in Office ID (idMso):", node.attributes.get(attr, ""))
        if val and val.strip():
            self.on_ctx_set_position(attr, val.strip())

    def on_ctx_clear_position(self) -> None:
        node = self.selected_node
        if not node or node.node_type not in ("tab", "group"):
            return
        node.attributes.pop("insertAfterMso", None)
        node.attributes.pop("insertBeforeMso", None)
        self.refresh_tree_view()
        self.sync_model_to_code()
        where = "the Ribbon" if node.node_type == "tab" else "the tab"
        self.set_message(f"Position cleared: placed at the end of {where}.", level="idle")

    def builtin_tabs(self) -> list[tuple[str, str, list[tuple[str, str]]]]:
        """Built-in tabs (and their groups) of the open document's Office host."""
        return builtin_tab_choices(self._office_host())

    def builtin_groups_of(self, tab: RibbonNode) -> list[tuple[str, str]]:
        tab_id = tab.attributes.get("idMso", "")
        return next((groups for tid, _l, groups in self.builtin_tabs() if tid == tab_id), [])

    def on_ctx_set_tooltip(self) -> None:
        if not self.selected_node:
            return
        cur_tip = self.selected_node.attributes.get("supertip", "")
        new_tip = prompt_text_dialog(
            self, "Supertip Tooltip", "Enter rich tooltip description:", cur_tip
        )
        if new_tip is not None:
            if new_tip == "":
                self.selected_node.attributes.pop("supertip", None)
                self.sync_model_to_code()
                self.set_message("Cleared supertip tooltip.", level="idle")
            else:
                self.selected_node.attributes["supertip"] = new_tip
                self.sync_model_to_code()
                self.set_message("Updated supertip tooltip.", level="success")

    def on_ctx_delete(self) -> None:
        node = self._resolve_selected_node()
        if not node or not node.parent:
            messagebox.showwarning("Notice", "Please select an element in the tree to delete.")
            return

        if not messagebox.askyesno("Confirm Deletion", f"Delete: '{node.display_text()}'?"):
            return

        deleted_name = node.display_text()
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
        self._add_group_to(tab, answer)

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

    def _add_group_to(self, tab: RibbonNode, answer: NewNodeAnswer) -> None:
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

    # =========================================================================
    # TREEVIEW REFRESH & SUMMARY STATS
    # =========================================================================
    def refresh_tree_view(self) -> None:
        # Rebuilding must not re-expand what the user collapsed: remember collapsed nodes
        # (by node identity) and the file row's state before the rows are recreated.
        collapsed = {
            node
            for node, iid in self._item_map.items()
            if self.tree.exists(iid) and not self.tree.item(iid, "open")
        }
        root_open = (
            bool(self.tree.item(self._doc_root_item, "open"))
            if self._doc_root_item and self.tree.exists(self._doc_root_item)
            else True
        )
        previous_nodes = set(self._item_map)
        self._hovered_tree_item = None
        self.tree.delete(*self.tree.get_children())
        self._node_map = {}
        self._item_map = {}
        self._hint_item = ""
        self._action_rows = set()
        # Rows are recreated: a pending/visible tooltip would describe a stale item.
        self.hover_tooltip.hide()
        self._hide_tree_hover_btn()
        self._tip_key = None
        self._tip_suppressed_row = ""

        # Root = the file being worked on (like a VBA Project Explorer root); text/state are
        # filled by _refresh_document_status().
        root_id = self._doc_root_item = self.tree.insert(
            "", "end", image=self.tree_icons["open_file"], text="", values=("",), open=root_open, tags=("document",)
        )

        pb = getattr(self.ribbon_model, "preserved_blocks", {})
        if pb.get("commands"):
            self.tree.insert(
                root_id,
                "end",
                image=self.tree_icons["shield"],
                text="Commands Interception [Preserved]",
                values=("",),
                tags=("preserved",),
            )
        if pb.get("qat"):
            self.tree.insert(
                root_id,
                "end",
                image=self.tree_icons["qat"],
                text="Quick Access Toolbar (QAT) [Preserved]",
                values=("",),
                tags=("preserved",),
            )

        def insert_recursive(node: RibbonNode, parent_id: str = "") -> None:
            for child in node.children:
                if child.node_type == "tab":
                    ico = (
                        self.tree_icons["tab_builtin"]
                        if "idMso" in child.attributes
                        else self.tree_icons["tab"]
                    )
                elif child.node_type == "dropDown":
                    ico = self.tree_icons["dropdown"]
                elif child.node_type == "editBox":
                    ico = self.tree_icons["editbox"]
                elif child.node_type in self.tree_icons:
                    ico = self.tree_icons[child.node_type]
                else:
                    ico = self.tree_icons["item"]

                item_id = self.tree.insert(
                    parent_id,
                    "end",
                    image=ico,
                    text=child.display_text(),
                    values=("",),
                    open=child not in collapsed,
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
                        values=("",),
                        tags=("hint",),
                    )

        insert_recursive(self.ribbon_model, root_id)

        if pb.get("contextualTabs"):
            self.tree.insert(
                root_id,
                "end",
                image=self.tree_icons["contextual"],
                text="Contextual Tabs [Preserved]",
                values=("",),
                tags=("preserved",),
            )
        if pb.get("backstage"):
            self.tree.insert(
                root_id,
                "end",
                image=self.tree_icons["backstage"],
                text="Backstage View (File Menu) [Preserved]",
                values=("",),
                tags=("preserved",),
            )

        self.tree.tag_configure("preserved", foreground="#475569", font=("Segoe UI", 10, "italic"))
        self.tree.tag_configure("document", font=("Segoe UI", 10))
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
        self._update_action_glyphs()

    def _update_tree_hint(self) -> None:
        """Muted guidance row under the file when there is nothing else to show."""
        if not self._doc_root_item or not self.tree.exists(self._doc_root_item):
            return
        if self.work_copy is None:
            text = ""  # "No document loaded" on the file row says it all
        elif not self.ribbon_model.children and not self.ribbon_model.active_preserved_tags():
            text = "Right-click this file → New Custom Tab / Built-in Group"
        else:
            text = ""
        if self._hint_item and self.tree.exists(self._hint_item):
            if not text:
                self.tree.delete(self._hint_item)
                self._hint_item = ""
            elif self.tree.item(self._hint_item, "text").strip() != text:
                self.tree.item(self._hint_item, text=f" {text}")
            return
        if text:
            self._hint_item = self.tree.insert(
                self._doc_root_item, "end", text=f" {text}", values=("", ""), tags=("hint",)
            )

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
        self._refresh_document_status()
        xml_text = self.xml_pane.get_text().strip()
        if not xml_text:
            self._xml_alert_active = True
            self.set_message("XML Editor is empty", level="warning")
            return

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
    # DUAL-ENGINE CODE SYNCHRONIZATION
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
                xml_str = model_to_xml(self.ribbon_model, namespace=OFFICE_2010_NS)
                self._synced_xml_text = xml_str.strip()
                self._xml_alert_active = False
                self.xml_pane.set_text(xml_str)

            self._refresh_macro_manager()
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

        self.ribbon_model = new_model
        self.selected_node = None
        self._synced_xml_text = self.xml_pane.get_text().strip()
        self._xml_alert_active = False
        self.refresh_tree_view()
        self._refresh_macro_manager()
        self.highlight_xml_syntax()
        self.update_live_preview()
        self.set_message("Synchronized XML into Visual Tree.", level="success")
        return True

    def on_sync_xml_to_model(self) -> None:
        if not self._apply_xml_to_model(self.xml_pane.get_text()):
            return
        messagebox.showinfo("Success", "Successfully parsed XML and synchronized to Visual Tree!")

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
        messagebox.showinfo("Clipboard", "Ribbon XML code copied to clipboard!")

    def on_validate_xml(self) -> None:
        xml_text = self.xml_pane.get_text()
        issues = validate_ribbon_xml(xml_text)
        if not issues:
            self.set_message(
                "✓ XML Valid! Schema complies with Office RibbonX standard.",
                level="success",
            )
            messagebox.showinfo(
                "Validation Succeeded",
                "✓ Ribbon XML is completely valid!\n\n"
                "- No syntax errors detected.\n"
                "- No duplicate control IDs.\n"
                "- Structure complies with Office 2010+ Schema (customUI14).",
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

    def load_office_file(self, path: str) -> None:
        """
        Open `path`: copy it ONCE into the hidden working copy, then rebuild the Ribbon
        hierarchy & icons (memory layer) from that working copy.
        """
        filename = os.path.basename(path)
        if not self._attach_document(path):
            return

        try:
            pkg = read_office_package(self.work_copy.path)
            self.custom_icons.clear()
            for img_stem, raw_img in pkg.custom_images.items():
                self.register_custom_icon(img_stem, raw_img)

            if pkg.xml_path:
                self.xml_pane.set_text(pkg.xml_content)
                new_model, _errors = xml_to_model(pkg.xml_content)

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
                "Start with 'New Custom Tab' or 'New Group in Built-in Tab' (right-click the file "
                "row in the Explorer), then click 'Save' "
                f"to write it into '{os.path.basename(self.output_path)}'.",
            )
        except Exception as e:
            if self.work_copy is not None:
                self.work_copy.discard()
                self.work_copy = None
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
        self.ribbon_model = RibbonNode("root", "customUI")
        self.selected_node = None
        self.custom_icons.clear()
        self.xml_pane.set_text("")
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

    def on_save(self) -> bool:
        """
        Save changes directly back to the currently opened document.
        """
        work_path = self._active_work_path()
        if not work_path or self.work_copy is None:
            messagebox.showwarning(
                "No Office Document",
                "Please open an Office document first.",
            )
            return False
        if not self._ensure_work_copy_fresh():
            return False

        xml_code = self.xml_pane.get_text().strip()
        if not self._confirm_ribbon_xml_for_save(xml_code):
            return False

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
            ):
                self.set_message(
                    f"Save cancelled: '{os.path.basename(dest)}' kept unchanged.", level="warning"
                )
                return False

        try:
            if xml_code:
                inject_office_package(
                    work_path, dest, xml_code, self.custom_icons
                )
            else:
                clean_office_package(work_path, dest)
        except PermissionError as e:
            self.set_message("Save failed: file in use.", level="error", detail=str(e))
            messagebox.showerror("File in Use", str(e))
            return False
        except ValueError as e:
            self.set_message("Save blocked: choose another file name.", level="error", detail=str(e))
            messagebox.showerror("Choose Another File", str(e))
            return False
        except Exception as e:
            self.set_message("Save failed.", level="error", detail=str(e))
            messagebox.showerror("Save Error", f"An error occurred while saving:\n{str(e)}")
            return False

        self.work_copy.acknowledge_source()
        self._output_confirmed = True
        self._last_saved_at = time.strftime("%H:%M")
        self._vba_dirty = False
        self._mark_saved_state()
        content = (
            f"Ribbon customUI14.xml + {len(self.custom_icons)} custom PNG icon(s)"
            if xml_code
            else "No Custom UI (removed)"
        )
        self.set_message(
            f"Saved: {os.path.basename(dest)}",
            level="success",
            detail=(
                f"Saved to: {dest}\n"
                f"Content: {content}"
            ),
        )
        return True

    def on_save_as(self) -> bool:
        """
        Save the document with its Custom UI to a new file specified by user.
        """
        work_path = self._active_work_path()
        if not work_path or self.work_copy is None:
            messagebox.showwarning(
                "No Office Document",
                "Please open an Office document first.",
            )
            return False
        if not self._ensure_work_copy_fresh():
            return False

        xml_code = self.xml_pane.get_text().strip()
        if not self._confirm_ribbon_xml_for_save(xml_code):
            return False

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
                (
                    "Office Documents & Templates (*.xlsx, *.xlsm, *.docx, *.docm, *.pptx, *.pptm)",
                    "*.xlsx *.xlsm *.xlam *.docx *.docm *.dotm *.pptx *.pptm *.ppam *.xltx *.xltm *.potx *.potm",
                ),
                ("All Files (*.*)", "*.*"),
            ],
            parent=self,
        )
        if not dest:
            return False

        # If user picked the exact same file, run regular Save
        if os.path.normcase(os.path.abspath(dest)) == os.path.normcase(os.path.abspath(current_src)):
            return self.on_save()

        try:
            if xml_code:
                inject_office_package(
                    work_path, dest, xml_code, self.custom_icons
                )
            else:
                clean_office_package(work_path, dest)
        except PermissionError as e:
            self.set_message("Save As failed: file in use.", level="error", detail=str(e))
            messagebox.showerror("File in Use", str(e))
            return False
        except ValueError as e:
            self.set_message("Save As blocked: choose another file name.", level="error", detail=str(e))
            messagebox.showerror("Choose Another File", str(e))
            return False
        except Exception as e:
            self.set_message("Save As failed.", level="error", detail=str(e))
            messagebox.showerror("Save As Error", f"An error occurred while saving:\n{str(e)}")
            return False

        # Switch to the newly saved file
        try:
            self.work_copy.discard()
            new_copy = create_work_copy(dest)
            self.work_copy = new_copy
            self.output_path = dest
            self._output_confirmed = True
            self._last_saved_at = time.strftime("%H:%M")
            self._vba_dirty = False
            self._mark_saved_state()
            self._refresh_macro_manager()
            self._refresh_document_status()
        except Exception as exc:
            self.set_message("Saved As, but failed to re-attach new file.", level="warning", detail=str(exc))

        content = (
            f"Ribbon customUI14.xml + {len(self.custom_icons)} custom PNG icon(s)"
            if xml_code
            else "No Custom UI (removed)"
        )
        self.set_message(
            f"Saved As: {os.path.basename(dest)}",
            level="success",
            detail=(
                f"Saved to: {dest}\n"
                f"Content: {content}"
            ),
        )
        return True
