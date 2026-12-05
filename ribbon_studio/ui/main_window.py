"""
Main Pure-GUI Visual Studio window (`RibbonDesignerStudio`) — Single-Source-of-Truth
Proposal A coordinator:
  - Top: MenuBar + CommandBar + Permanently Docked Full-Width Interactive Ribbon Canvas
  - Bottom Left (30%): Ribbon Structure Explorer (search filter, drag-drop, quick insert)
  - Bottom Right (70%): Tabbed Visual Workspace (Properties | VBA Macros | Icons)
  - Core I/O: OpenXML safe working-copy packaging + File > XML Exchange (Import/Export/Copy)
"""

import os
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from ..config import (
    C_ACCENT,
    C_BG_CARD,
    C_BG_WINDOW,
    C_BORDER,
    C_BORDER_HOVER,
    C_CHIP_BG,
    C_CHIP_HOVER,
    C_DANGER,
    C_SUCCESS_BG,
    C_SUCCESS_TEXT,
    C_SURFACE_SUBTLE,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_TEXT_SECONDARY,
    C_TREE_BG,
    C_TREE_FG,
    C_TREE_HOVER_BG,
    C_TREE_SEL_BG,
    C_TREE_SEL_FG,
    C_WARNING_BG,
    C_WARNING_TEXT,
    FONT_UI_BODY,
    FONT_UI_BODY_BOLD,
    FONT_UI_CAPTION,
    FONT_UI_CAPTION_BOLD,
    FONT_UI_TREE,
    __app_name__,
    __version__,
    add_recent_file,
    clear_recent_files,
    get_recent_files,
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
    VbaProjectSnapshot,
    WorkCopy,
    atomic_copy_file,
    build_ribbon_preview,
    builtin_tab_choices,
    check_file_open_by_other_app,
    clean_office_package,
    create_session_backup,
    create_work_copy,
    detect_office_host,
    find_leftover_work_copy,
    generate_vba_code,
    inject_office_package,
    launch_document_in_office,
    list_session_backups,
    model_to_xml,
    read_office_package,
    read_vba_project_com,
    validate_ribbon_model,
    validate_ribbon_xml,
    verify_office_package,
    xml_to_model,
)
from ..core.vba_com import office_doc_has_unsaved_changes
from ..models import (
    RE_NODE_ID,
    RibbonNode,
    derive_node_id,
    macro_attr_key,
    node_title,
)
from .dialogs import (
    DropdownItemsDialog,
    IconPickerDialog,
    group_position_choices,
    prompt_label_id_dialog,
    prompt_text_dialog,
    run_vba_scan_async,
    show_vba_scan_error,
    show_vba_stub_dialog,
    tab_position_choices,
)
from .explorer_pane import ExplorerPane
from .icons import UIIconVault
from .icons_pane import CustomIconsPane
from .macro_manager import MacroManagerPane
from .preview_pane import LivePreviewPane
from .properties_inspector import PropertiesInspector
from .tooltip import attach_tooltip
from .widgets import (
    FlatMenuBar,
    FlatPopupMenu,
    button_icon_size,
    create_studio_button,
)
from .workspace_tabs import WorkspaceTabsPane

_TREE_ROW_HEIGHT = 30
_SCROLLBAR_SIZE = 14
_SPLIT_DEFAULT_RATIO = 0.30
_SPLIT_LEFT_MIN = 250
_SPLIT_RIGHT_MIN = 460
_SPLIT_SASH_WIDTH = 8


class RibbonDesignerStudio(tk.Tk):
    """Pure-GUI Visual Office Ribbon Studio (Single Source of Truth: `self.ribbon_model`)."""

    _MESSAGE_COLORS = {
        "idle": C_TEXT_SECONDARY,
        "active": C_ACCENT,
        "success": C_SUCCESS_TEXT,
        "warning": C_WARNING_TEXT,
        "error": C_DANGER,
    }

    def __init__(self, initial_file: str | None = None):
        super().__init__()
        self.withdraw()
        self.title(f"{__app_name__} v{__version__}")
        self.configure(bg=C_BG_WINDOW)

        # Document & Working-Copy Layer
        self.work_copy: WorkCopy | None = None
        self.output_path: str = ""
        self._last_saved_at: str = ""
        self._detected_host: str | None = None
        self._detected_macro_enabled: bool | None = None

        # Single Source of Truth Ribbon Model Layer
        self.ribbon_model: RibbonNode = RibbonNode("root", "customUI")
        self.selected_node: RibbonNode | None = None
        self._xml_namespace: str = OFFICE_2010_NS
        self._xml_part_label: str = "customUI14.xml"
        self.custom_icons: dict[str, bytes] = {}
        self._tree_undo_stack: list[tuple[RibbonNode, str, dict[str, bytes], str, str]] = []
        self._tree_redo_stack: list[tuple[RibbonNode, str, dict[str, bytes], str, str]] = []
        self._clipboard_node: RibbonNode | None = None
        self._vba_dirty: bool = False
        self._saved_signature: tuple = ("", OFFICE_2010_NS, ())

        # VBA COM State
        self.vba_snapshot: VbaProjectSnapshot | None = None
        self._vba_scanning: bool = False
        self._vba_scan_error: str | None = None

        # UI State & Icons (bound to THIS Tk interpreter)
        self._message_detail: str = ""
        self._split_ratio: float = _SPLIT_DEFAULT_RATIO
        self._split_last_width: int = 0
        self._split_after_id: str | None = None
        self._initial_load_after_id: str | None = None
        self.ui_icons = UIIconVault.get_photos(16, master=self)
        self.ui_disabled_icons = UIIconVault.get_disabled_photos(16, master=self)
        self._tree_icon_size = min(button_icon_size(self), _TREE_ROW_HEIGHT - 4)
        self.tree_icons = UIIconVault.get_photos(self._tree_icon_size, master=self)

        self._init_theme()
        self._build_ui()

        self.update_idletasks()
        scr_w = self.winfo_screenwidth()
        scr_h = self.winfo_screenheight()
        w = min(1320, int(scr_w * 0.90))
        h = min(800, int(scr_h * 0.88))
        x = max(0, (scr_w - w) // 2)
        y = max(0, (scr_h - h) // 2)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(980, 600)

        self._set_app_icon()
        self.deiconify()

        self.notify_model_changed()
        self.set_message("Ready", level="idle")

        self.protocol("WM_DELETE_WINDOW", self.on_close_request)
        self._bind_shortcuts()

        if initial_file and os.path.isfile(initial_file):
            self._initial_load_after_id = self.after_idle(
                lambda p=initial_file: self._run_initial_load(p)
            )

    def _run_initial_load(self, path: str) -> None:
        self._initial_load_after_id = None
        if self.winfo_exists():
            self.load_office_file(path)

    # =========================================================================
    # THEME & ICON SETUP
    # =========================================================================
    def _set_app_icon(self) -> None:
        ico_file = resource_path("assets/app.ico")
        if os.path.exists(ico_file):
            try:
                self.iconbitmap(default=ico_file)
            except tk.TclError:
                pass

    def _init_theme(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(
            "Treeview",
            background=C_TREE_BG,
            fieldbackground=C_TREE_BG,
            foreground=C_TREE_FG,
            rowheight=_TREE_ROW_HEIGHT,
            font=FONT_UI_TREE,
            borderwidth=0,
            relief="flat",
            indent=18,
        )
        style.map(
            "Treeview",
            background=[("selected", C_TREE_SEL_BG)],
            foreground=[("selected", C_TREE_SEL_FG)],
        )
        style.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        style.layout(
            "Treeview.Item",
            [
                (
                    "Treeitem.padding",
                    {
                        "sticky": "nswe",
                        "children": [
                            ("Treeitem.image", {"side": "left", "sticky": ""}),
                            (
                                "Treeitem.focus",
                                {
                                    "side": "left",
                                    "sticky": "",
                                    "children": [("Treeitem.text", {"side": "left", "sticky": ""})],
                                },
                            ),
                        ],
                    },
                )
            ],
        )

        for orient in ("Vertical", "Horizontal"):
            sname = f"{orient}.TScrollbar"
            style.configure(
                sname,
                background=C_CHIP_BG,
                troughcolor=C_SURFACE_SUBTLE,
                bordercolor=C_SURFACE_SUBTLE,
                arrowcolor=C_TEXT_MUTED,
                lightcolor=C_CHIP_BG,
                darkcolor=C_CHIP_BG,
                gripcount=0,
                width=_SCROLLBAR_SIZE,
            )
            style.map(
                sname,
                background=[("active", C_CHIP_HOVER), ("pressed", C_BORDER_HOVER)],
            )

    def _focus_in_text_input(self) -> bool:
        try:
            w = self.focus_get()
        except (tk.TclError, KeyError):
            return False
        return isinstance(w, (tk.Entry, tk.Text))

    def _bind_shortcuts(self) -> None:
        always = (
            ("<Control-o>", self.on_open_file),
            ("<Control-O>", self.on_open_file),
            ("<Control-s>", self.on_save),
            ("<Control-S>", self.on_save_as),
            ("<Control-Shift-s>", self.on_save_as),
            ("<Control-Shift-S>", self.on_save_as),
            ("<Control-w>", self.on_close_document),
            ("<Control-W>", self.on_close_document),
            ("<F9>", self.on_test_in_office),
        )
        for seq, action in always:
            self.bind(seq, lambda _e, a=action: (a(), "break")[1])

        non_text = (
            ("<Control-z>", self.on_tree_undo),
            ("<Control-Z>", self.on_tree_undo),
            ("<Control-y>", self.on_tree_redo),
            ("<Control-Y>", self.on_tree_redo),
            ("<Control-d>", self.on_duplicate_node),
            ("<Control-D>", self.on_duplicate_node),
            ("<Control-c>", self.on_copy_node),
            ("<Control-C>", self.on_copy_node),
            ("<Control-v>", self.on_paste_node),
            ("<Control-V>", self.on_paste_node),
            ("<F2>", self.on_ctx_rename),
            ("<Delete>", self.on_ctx_delete),
            ("<Alt-Up>", self.on_move_up),
            ("<Alt-Down>", self.on_move_down),
        )
        for seq, action in non_text:
            self.bind(
                seq,
                lambda _e, a=action: None if self._focus_in_text_input() else (a(), "break")[1],
            )

    # =========================================================================
    # UI CONSTRUCTION (PROPOSAL A — PURE-GUI VISUAL STUDIO)
    # =========================================================================
    def _build_ui(self) -> None:
        self._build_menubar()

        self.main_container = tk.Frame(self, bg=C_BG_WINDOW, padx=12, pady=0)
        self.main_container.pack(fill="both", expand=True)

        self._build_status_bar()
        self._build_welcome_screen()

        self.studio_body = tk.Frame(self.main_container, bg=C_BG_WINDOW)
        self._build_command_bar()
        self._build_top_ribbon_canvas()
        self._build_bottom_workspace()

    def _build_welcome_screen(self) -> None:
        """Minimal Single-Column Welcome Studio shown when no document is open (zero dead voids)."""
        self.welcome_frame = tk.Frame(self.main_container, bg=C_BG_WINDOW)

        card = tk.Frame(
            self.welcome_frame,
            bg=C_BG_CARD,
            highlightbackground=C_BORDER,
            highlightthickness=1,
            padx=40,
            pady=32,
        )
        card.place(relx=0.5, rely=0.47, anchor="center", width=660)

        # Header emblem + title
        self._welcome_icons_32 = UIIconVault.get_photos(32, master=self)
        top = tk.Frame(card, bg=C_BG_CARD)
        top.pack(fill="x")
        tk.Label(
            top,
            image=self._welcome_icons_32.get("office_excel", ""),
            bg=C_BG_CARD,
        ).pack(side="left", padx=(0, 12))

        title_col = tk.Frame(top, bg=C_BG_CARD)
        title_col.pack(side="left", fill="x", expand=True)
        tk.Label(
            title_col,
            text=f"{__app_name__}",
            font=("Segoe UI", 17, "bold"),
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            anchor="w",
        ).pack(fill="x")
        tk.Label(
            title_col,
            text="Design custom Excel, Word & PowerPoint ribbons visually — zero XML coding required.",
            font=("Segoe UI", 10),
            bg=C_BG_CARD,
            fg=C_TEXT_MUTED,
            anchor="w",
        ).pack(fill="x", pady=(2, 0))

        # Primary CTA row
        cta_row = tk.Frame(card, bg=C_BG_CARD, pady=18)
        cta_row.pack(fill="x")
        self._welcome_open_btn = create_studio_button(
            cta_row,
            "Open Office File...  (Ctrl+O)",
            self.on_open_file,
            primary=True,
        )
        self._welcome_open_btn.pack(side="left")

        # Recent Documents section
        self._welcome_recents_wrap = tk.Frame(card, bg=C_BG_CARD)
        self._welcome_recents_wrap.pack(fill="x", pady=(0, 14))

        # Subtle divider + 3-step workflow strip
        tk.Frame(card, bg=C_BORDER, height=1).pack(fill="x", pady=(4, 14))
        steps_row = tk.Frame(card, bg=C_BG_CARD)
        steps_row.pack(fill="x")
        step_specs = (
            ("1. Open Document", "Supports .xlsm, .docx, .pptx with safe working copy"),
            ("2. Design Visually", "Click directly on the Ribbon to add tabs, icons & controls"),
            ("3. Link VBA & Test", "Scan macros, fix signatures & test in Office (F9)"),
        )
        for idx, (st_title, st_desc) in enumerate(step_specs):
            col = tk.Frame(steps_row, bg=C_SURFACE_SUBTLE, padx=10, pady=8)
            col.grid(row=0, column=idx, sticky="nsew", padx=(0 if idx == 0 else 8, 0))
            steps_row.columnconfigure(idx, weight=1, uniform="welcome_step")
            tk.Label(
                col, text=st_title, font=FONT_UI_BODY_BOLD, bg=C_SURFACE_SUBTLE, fg=C_ACCENT, anchor="w"
            ).pack(fill="x")
            tk.Label(
                col,
                text=st_desc,
                font=FONT_UI_CAPTION,
                bg=C_SURFACE_SUBTLE,
                fg=C_TEXT_MUTED,
                anchor="w",
                justify="left",
                wraplength=170,
            ).pack(fill="x", pady=(2, 0))

    def _refresh_welcome_recents(self) -> None:
        for child in self._welcome_recents_wrap.winfo_children():
            child.destroy()
        recents = get_recent_files(existing_only=True)[:5]
        if not recents:
            return
        tk.Label(
            self._welcome_recents_wrap,
            text="RECENT DOCUMENTS",
            font=FONT_UI_CAPTION_BOLD,
            bg=C_BG_CARD,
            fg=C_TEXT_MUTED,
            anchor="w",
        ).pack(fill="x", pady=(0, 6))

        list_box = tk.Frame(
            self._welcome_recents_wrap,
            bg=C_BG_CARD,
            highlightbackground=C_BORDER,
            highlightthickness=1,
        )
        list_box.pack(fill="x")
        for idx, path in enumerate(recents):
            if idx > 0:
                tk.Frame(list_box, bg="#eef2f7", height=1).pack(fill="x")
            ext = os.path.splitext(path)[1].lower()
            ico_key = (
                "office_word" if ext.startswith((".doc", ".dot"))
                else "office_powerpoint" if ext.startswith((".ppt", ".pot"))
                else "office_excel"
            )
            row = tk.Frame(list_box, bg=C_BG_CARD, padx=10, pady=7, cursor="hand2")
            row.pack(fill="x")
            ico = tk.Label(row, image=self.ui_icons.get(ico_key, ""), bg=C_BG_CARD, cursor="hand2")
            ico.pack(side="left", padx=(0, 8))
            name_lbl = tk.Label(
                row, text=os.path.basename(path), font=FONT_UI_BODY_BOLD, bg=C_BG_CARD, fg=C_TEXT_PRIMARY, cursor="hand2"
            )
            name_lbl.pack(side="left")
            dir_lbl = tk.Label(
                row, text=os.path.dirname(path), font=FONT_UI_CAPTION, bg=C_BG_CARD, fg=C_TEXT_MUTED, anchor="e", cursor="hand2"
            )
            dir_lbl.pack(side="right", fill="x", expand=True, padx=(12, 0))
            ws = (row, ico, name_lbl, dir_lbl)

            def _enter(_e, items=ws):
                for w in items:
                    w.configure(bg=C_TREE_HOVER_BG)

            def _leave(_e, items=ws):
                for w in items:
                    w.configure(bg=C_BG_CARD)

            def _click(_e, p=path):
                self._open_recent_file(p)

            for w in ws:
                w.bind("<Enter>", _enter, add="+")
                w.bind("<Leave>", _leave, add="+")
                w.bind("<Button-1>", _click, add="+")

    def _sync_workspace_visibility(self) -> None:
        has_doc = self.work_copy is not None
        if has_doc:
            if self.welcome_frame.winfo_manager():
                self.welcome_frame.pack_forget()
            if not self.studio_body.winfo_manager():
                self.studio_body.pack(side="top", fill="both", expand=True)
        else:
            self._refresh_welcome_recents()
            if self.studio_body.winfo_manager():
                self.studio_body.pack_forget()
            if not self.welcome_frame.winfo_manager():
                self.welcome_frame.pack(side="top", fill="both", expand=True)

    def _build_menubar(self) -> None:
        menubar = FlatMenuBar(self)
        menubar.pack(side="top", fill="x")
        self.menubar = menubar
        self._menus: dict[str, FlatPopupMenu] = {}

        def make_menu() -> FlatPopupMenu:
            return FlatPopupMenu(self)

        def icon_opts(key: str) -> dict[str, object]:
            return {
                "image": self.ui_icons[key],
                "disabled_image": self.ui_disabled_icons[key],
            }

        def menu(title: str, refresh=None) -> FlatPopupMenu:
            m = menubar.add_menu(title, postcommand=refresh)
            self._menus[title] = m
            return m

        # File Menu (includes XML Exchange submenu — zero XML editor)
        m = menu("File", self._refresh_file_menu)
        m.add_command(label="Open...", accelerator="Ctrl+O", command=self.on_open_file, **icon_opts("open_file"))
        self._recent_menu = make_menu()
        m.add_cascade(label="Open Recent", menu=self._recent_menu, **icon_opts("open_file"))
        m.add_command(label="Close", accelerator="Ctrl+W", command=self.on_close_document, **icon_opts("clear"))
        m.add_command(label="Save", accelerator="Ctrl+S", command=self.on_save, **icon_opts("save"))
        m.add_command(label="Save As...", accelerator="Ctrl+Shift+S", command=self.on_save_as, **icon_opts("save"))
        m.add_separator()
        xml_ex = make_menu()
        xml_ex.add_command(label="Import XML File...", command=self.on_import_xml_file, **icon_opts("open_file"))
        xml_ex.add_command(label="Export XML File...", command=self.on_export_xml_file, **icon_opts("save"))
        xml_ex.add_command(label="Copy XML to Clipboard", command=self.on_copy_xml, **icon_opts("copy"))
        m.add_cascade(label="XML Exchange", menu=xml_ex, **icon_opts("sync"))
        m.add_separator()
        m.add_command(label="Test in Office", accelerator="F9", command=self.on_test_in_office, **icon_opts("vba_scan"))
        m.add_command(label="Restore Session Backup...", command=self.on_restore_backup, **icon_opts("sync"))
        m.add_separator()
        m.add_command(label="Remove Custom UI...", command=self.on_remove_custom_ui, **icon_opts("delete"))
        m.add_separator()
        m.add_command(label="Exit", command=self.on_close_request, **icon_opts("clear"))

        # Edit Menu
        m = menu("Edit", self._refresh_edit_menu)
        m.add_command(label="Undo", accelerator="Ctrl+Z", command=self.on_tree_undo, **icon_opts("sync"))
        m.add_command(label="Redo", accelerator="Ctrl+Y", command=self.on_tree_redo, **icon_opts("sync"))
        m.add_separator()
        m.add_command(label="Duplicate", accelerator="Ctrl+D", command=self.on_duplicate_node, **icon_opts("copy"))
        m.add_command(label="Copy Node", accelerator="Ctrl+C", command=self.on_copy_node, **icon_opts("copy"))
        m.add_command(label="Paste Node", accelerator="Ctrl+V", command=self.on_paste_node, **icon_opts("insert_after"))
        m.add_separator()
        m.add_command(label="Rename Label...", accelerator="F2", command=self.on_ctx_rename, **icon_opts("rename"))
        m.add_command(label="Move Up", accelerator="Alt+Up", command=self.on_move_up, **icon_opts("move_up"))
        m.add_command(label="Move Down", accelerator="Alt+Down", command=self.on_move_down, **icon_opts("move_down"))
        m.add_separator()
        m.add_command(label="Delete", accelerator="Del", command=self.on_ctx_delete, **icon_opts("delete"))

        # Insert Menu
        m = menu("Insert", self._refresh_insert_menu)
        m.add_command(label="New Custom Tab...", command=self.on_add_tab, **icon_opts("add_tab"))
        m.add_command(label="New Group in Built-in Tab...", command=self.on_add_builtin_group, **icon_opts("tab_builtin"))
        m.add_command(label="Add Group inside Tab...", command=self.on_add_group, **icon_opts("add_group"))
        controls = make_menu()
        for label, ico_key, cmd in (
            ("Button...", "button", self.on_add_button),
            ("DropDown...", "dropdown", self.on_add_dropdown),
            ("EditBox...", "editbox", self.on_add_editbox),
            ("Menu...", "menu", self.on_add_menu),
            ("CheckBox...", "checkbox", lambda: self.on_add_special_control("checkBox")),
            ("ToggleButton...", "togglebutton", lambda: self.on_add_special_control("toggleButton")),
            ("Separator", "separator", self.on_add_separator),
        ):
            controls.add_command(label=label, command=cmd, **icon_opts(ico_key))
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

        # Tools Menu
        m = menu("Tools", self._refresh_tools_menu)
        m.add_command(label="Test in Office", accelerator="F9", command=self.on_test_in_office, **icon_opts("vba_scan"))
        m.add_separator()
        m.add_command(label="VBA Macros Tab", command=lambda: self.open_macro_manager(), **icon_opts("macro"))
        m.add_command(label="Custom Icons Tab", command=self.on_open_custom_icons, **icon_opts("image"))
        m.add_separator()
        m.add_command(label="Scan VBA Project", command=self.on_scan_vba, **icon_opts("vba_scan"))
        m.add_command(label="Generate All VBA Callbacks...", command=self.on_generate_all_vba, **icon_opts("copy"))

    def _build_command_bar(self) -> None:
        bar = tk.Frame(self.studio_body, bg=C_BG_WINDOW, pady=6)
        bar.pack(side="top", fill="x")

        self.btn_open = create_studio_button(
            bar,
            "Open",
            self.on_open_file,
            variant="chip",
            icon=self.ui_icons["open_file"],
            disabled_icon=self.ui_disabled_icons["open_file"],
            tooltip="Open",
            tooltip_shortcut="Ctrl+O",
        )
        self.btn_open.pack(side="left", padx=(0, 6))

        self.btn_save = create_studio_button(
            bar,
            "Save",
            self.on_save,
            variant="chip",
            icon=self.ui_icons["save"],
            disabled_icon=self.ui_disabled_icons["save"],
            tooltip="Save",
            tooltip_shortcut="Ctrl+S",
        )
        self.btn_save.pack(side="left", padx=(0, 10))

        self.btn_undo = create_studio_button(
            bar,
            "Undo",
            self.on_tree_undo,
            variant="chip",
            tooltip="Undo",
            tooltip_shortcut="Ctrl+Z",
        )
        self.btn_undo.pack(side="left", padx=(0, 4))

        self.btn_redo = create_studio_button(
            bar,
            "Redo",
            self.on_tree_redo,
            variant="chip",
            tooltip="Redo",
            tooltip_shortcut="Ctrl+Y",
        )
        self.btn_redo.pack(side="left", padx=(0, 10))

        self.btn_test = create_studio_button(
            bar,
            "Test in Office",
            self.on_test_in_office,
            variant="chip",
            icon=self.ui_icons["vba_scan"],
            disabled_icon=self.ui_disabled_icons["vba_scan"],
            tooltip="Test in Office",
            tooltip_shortcut="F9",
        )
        self.btn_test.pack(side="left")

        # Right-aligned Document Pill
        self._doc_pill = tk.Label(
            bar,
            text="No document open",
            font=FONT_UI_CAPTION_BOLD,
            bg=C_SURFACE_SUBTLE,
            fg=C_TEXT_MUTED,
            highlightbackground=C_BORDER,
            highlightthickness=1,
            padx=10,
            pady=4,
        )
        self._doc_pill.pack(side="right")
        attach_tooltip(self._doc_pill, self._get_document_status_tooltip)

    def _build_top_ribbon_canvas(self) -> None:
        self.ribbon_canvas = LivePreviewPane(
            self.studio_body,
            ui_icons=self.ui_icons,
            on_select_key=self.select_node_by_key,
            on_open_file=self.on_open_file,
            on_open_recent=self._open_recent_file,
            on_add_tab=self.on_add_tab,
            on_add_builtin_group=self.on_add_builtin_group,
            on_add_group=self._on_canvas_add_group,
            on_add_control=self._on_canvas_add_control,
            on_apply_template=self.on_apply_template,
        )
        self.ribbon_canvas.pack(side="top", fill="x", pady=(0, 8))

    def _build_bottom_workspace(self) -> None:
        self.workspace = tk.PanedWindow(
            self.studio_body,
            orient="horizontal",
            bg=C_BG_WINDOW,
            bd=0,
            sashwidth=_SPLIT_SASH_WIDTH,
            sashrelief="flat",
            sashcursor="sb_h_double_arrow",
            showhandle=False,
            opaqueresize=True,
        )
        self.workspace.pack(side="top", fill="both", expand=True)
        self.workspace.bind("<Configure>", self._apply_split_ratio, add="+")
        self.workspace.bind("<ButtonRelease-1>", self._remember_split_ratio, add="+")

        # Left Pane: Full-Height Structure Explorer
        self.explorer_pane = ExplorerPane(
            self.workspace,
            studio=self,
            on_select_node=self._on_explorer_selection,
        )
        self.workspace.add(self.explorer_pane, minsize=_SPLIT_LEFT_MIN, stretch="always")

        # Right Pane: Tabbed Visual Workspace (Properties | VBA Macros | Icons)
        self.workspace_tabs = WorkspaceTabsPane(
            self.workspace,
            on_before_switch=self._flush_inspector_edits,
            on_after_switch=self._on_workspace_tab_changed,
        )
        self.workspace.add(self.workspace_tabs, minsize=_SPLIT_RIGHT_MIN, stretch="always")

        self.properties_inspector = PropertiesInspector(self.workspace_tabs.content_area, studio=self)
        self.macro_pane = MacroManagerPane(self.workspace_tabs.content_area, studio=self)
        self.icons_pane = CustomIconsPane(self.workspace_tabs.content_area, studio=self)

        self.workspace_tabs.add_tab("properties", "Properties", self.properties_inspector, icon=self.ui_icons["rename"])
        self.workspace_tabs.add_tab("vba", "VBA Macros", self.macro_pane, icon=self.ui_icons["macro"])
        self.workspace_tabs.add_tab("icons", "Icons", self.icons_pane, icon=self.ui_icons["image"])

    def _build_status_bar(self) -> None:
        bar = tk.Frame(self.main_container, bg=C_BG_WINDOW, pady=5)
        bar.pack(side="bottom", fill="x")

        self.lbl_status = tk.Label(
            bar,
            text="Ready",
            font=FONT_UI_BODY,
            bg=C_BG_WINDOW,
            fg=C_TEXT_SECONDARY,
            anchor="w",
        )
        self.lbl_status.pack(side="left", fill="x", expand=True)
        attach_tooltip(self.lbl_status, lambda: self._message_detail)

        self.lbl_meta = tk.Label(
            bar,
            text="",
            font=FONT_UI_CAPTION,
            bg=C_BG_WINDOW,
            fg=C_TEXT_MUTED,
            anchor="e",
        )
        self.lbl_meta.pack(side="right")

    # =========================================================================
    # SPLITTER RATIO
    # =========================================================================
    def _split_position_for(self, width: int, ratio: float) -> int:
        x = int(width * ratio)
        upper = width - _SPLIT_RIGHT_MIN - _SPLIT_SASH_WIDTH
        return max(_SPLIT_LEFT_MIN, min(x, upper)) if upper >= _SPLIT_LEFT_MIN else _SPLIT_LEFT_MIN

    def _apply_split_ratio(self, _event=None) -> None:
        width = self.workspace.winfo_width()
        if width <= 1 or width == self._split_last_width:
            return
        self._split_last_width = width
        if self._split_after_id is not None:
            try:
                self.after_cancel(self._split_after_id)
            except tk.TclError:
                pass
        self._split_after_id = self.after_idle(self._place_sash)

    def _place_sash(self) -> None:
        self._split_after_id = None
        if not self.winfo_exists():
            return
        w = self.workspace.winfo_width()
        if w > _SPLIT_LEFT_MIN + _SPLIT_RIGHT_MIN:
            try:
                self.workspace.sash_place(0, self._split_position_for(w, self._split_ratio), 0)
            except tk.TclError:
                pass

    def _remember_split_ratio(self, _event=None) -> None:
        w = self.workspace.winfo_width()
        if w > _SPLIT_LEFT_MIN + _SPLIT_RIGHT_MIN:
            try:
                sx, _ = self.workspace.sash_coord(0)
                self._split_ratio = max(0.18, min(0.55, sx / w))
            except tk.TclError:
                pass

    # =========================================================================
    # MENU REFRESHERS
    # =========================================================================
    def _set_menu_states(self, title: str, states: dict[str, bool]) -> None:
        m = self._menus[title]
        for label, enabled in states.items():
            m.entryconfigure(label, state="normal" if enabled else "disabled")

    def _refresh_file_menu(self) -> None:
        has_doc = self.work_copy is not None
        has_backup = bool(has_doc and self.work_copy and list_session_backups(self.work_copy.source_path))
        self._recent_menu.delete(0, "end")
        recents = get_recent_files(existing_only=True)
        if recents:
            for idx, r_path in enumerate(recents[:10], start=1):
                ext = os.path.splitext(r_path)[1].lower()
                r_ico = (
                    "office_word" if ext.startswith((".doc", ".dot"))
                    else "office_powerpoint" if ext.startswith((".ppt", ".pot"))
                    else "office_excel" if ext.startswith(".xls")
                    else "open_file"
                )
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
                command=lambda: (clear_recent_files(), self.set_message("Cleared recent files list.")),
            )
        else:
            self._recent_menu.add_command(label="(No recent files)", state="disabled")

        self._set_menu_states(
            "File",
            {
                "Close": has_doc,
                "Save": has_doc,
                "Save As...": has_doc,
                "XML Exchange": has_doc,
                "Test in Office": has_doc,
                "Restore Session Backup...": has_backup,
                "Remove Custom UI...": has_doc,
            },
        )

    def _refresh_edit_menu(self) -> None:
        node = self.selected_node
        is_node = node is not None
        builtin_tab = is_node and node.node_type == "tab" and "idMso" in node.attributes
        self._set_menu_states(
            "Edit",
            {
                "Undo": bool(self._tree_undo_stack),
                "Redo": bool(self._tree_redo_stack),
                "Duplicate": is_node and not builtin_tab,
                "Copy Node": is_node and not builtin_tab,
                "Paste Node": self._clipboard_node is not None,
                "Rename Label...": is_node and not builtin_tab and node.node_type not in ("separator", "menuSeparator"),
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
                "Add Group inside Tab...": has_doc and self._get_target_tab() is not None,
                "Insert Control": has_doc and self._get_target_group() is not None,
                "Apply Starter Template": has_doc,
            },
        )

    def _refresh_tools_menu(self) -> None:
        has_doc = self.work_copy is not None
        self._set_menu_states(
            "Tools",
            {
                "Test in Office": has_doc,
                "Scan VBA Project": has_doc,
                "Generate All VBA Callbacks...": has_doc,
            },
        )

    # =========================================================================
    # SINGLE SOURCE OF TRUTH & UNIFIED REFRESH
    # =========================================================================
    def _office_host(self) -> str:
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

    def _model_has_custom_ui(self) -> bool:
        m = self.ribbon_model
        if m.children or m.active_preserved_tags():
            return True
        if m.attributes.get("onLoad"):
            return True
        rib_attrs = m.preserved_blocks.get("ribbon_attribs", {})
        return bool(rib_attrs.get("startFromScratch") == "true")

    def _serialize_current_xml(self) -> str:
        if not self._model_has_custom_ui():
            return ""
        return model_to_xml(self.ribbon_model, namespace=self._xml_namespace)

    def _icons_signature(self) -> tuple:
        return tuple(sorted((k, hash(v)) for k, v in self.custom_icons.items()))

    def _current_design_signature(self, xml_str: str | None = None) -> tuple:
        raw_xml = self._serialize_current_xml() if xml_str is None else xml_str
        return (raw_xml.strip(), self._xml_namespace, self._icons_signature())

    def _mark_saved_state(self, xml_str: str | None = None) -> None:
        self._saved_signature = self._current_design_signature(xml_str=xml_str)
        self._vba_dirty = False
        self._refresh_document_status(xml_str=xml_str)

    def _unsaved_parts(self, xml_str: str | None = None) -> list[str]:
        if self.work_copy is None:
            return []
        cur_xml, cur_ns, cur_icons = self._current_design_signature(xml_str=xml_str)
        saved_xml, saved_ns, saved_icons = self._saved_signature
        parts = []
        if cur_xml != saved_xml or cur_ns != saved_ns:
            parts.append("Ribbon Design")
        if cur_icons != saved_icons:
            parts.append("Custom Icons")
        if self._vba_dirty:
            parts.append("VBA Code")
        return parts

    def is_dirty(self, xml_str: str | None = None) -> bool:
        return bool(self._unsaved_parts(xml_str=xml_str))

    def _flush_inspector_edits(self) -> None:
        if hasattr(self, "properties_inspector"):
            self.properties_inspector.flush_pending_edits()

    def _on_workspace_tab_changed(self, key: str) -> None:
        if key == "vba":
            self.macro_pane.refresh(select=self.selected_node)
        elif key == "icons":
            self.icons_pane.refresh()
        elif key == "properties":
            self.properties_inspector.refresh()

    def _selected_preview_key(self) -> str | None:
        n = self.selected_node
        if n is None:
            return None
        return n.attributes.get("idMso") or n.attributes.get("idQ") or n.node_id

    def notify_model_changed(self) -> None:
        """Single unified UI sync from `self.ribbon_model` to all Pure-GUI panes."""
        self._sync_workspace_visibility()
        has_doc = self.work_copy is not None
        if not has_doc:
            self._refresh_document_status(xml_str="")
            return

        host = self._office_host()
        host_label = {"excel": "Excel", "word": "Word", "powerpoint": "PowerPoint"}[host]
        xml_str = self._serialize_current_xml()
        pv = build_ribbon_preview(xml_str, host=host) if xml_str else build_ribbon_preview("", host=host)

        self.ribbon_canvas.update_preview(
            pv,
            self.custom_icons,
            host_label=host_label,
            has_document=True,
            selected_key=self._selected_preview_key(),
            preserved_tags=self.ribbon_model.active_preserved_tags(),
            recent_files=[],
        )
        self.explorer_pane.refresh()

        active_tab = self.workspace_tabs.active_tab()
        if active_tab == "properties":
            self.properties_inspector.refresh()
        elif active_tab == "vba":
            self.macro_pane.refresh(select=self.selected_node)
        elif active_tab == "icons":
            self.icons_pane.refresh()

        vba_badge, vba_level = self.macro_pane.badge_summary()
        self.workspace_tabs.set_badge("vba", vba_badge, vba_level)
        icon_n = len(self.custom_icons)
        self.workspace_tabs.set_badge("icons", str(icon_n) if icon_n else "", "idle")

        self._refresh_document_status(xml_str=xml_str)

    def _refresh_document_status(self, xml_str: str | None = None) -> None:
        has_doc = self.work_copy is not None
        dirty = self.is_dirty(xml_str=xml_str)

        self.btn_save.set_variant("primary" if (has_doc and dirty) else "chip")
        self.btn_save.config(state="normal" if has_doc else "disabled")
        self.btn_undo.config(state="normal" if self._tree_undo_stack else "disabled")
        self.btn_redo.config(state="normal" if self._tree_redo_stack else "disabled")
        self.btn_test.config(state="normal" if has_doc else "disabled")

        if not has_doc:
            self._doc_pill.configure(
                text="No document open",
                bg=C_SURFACE_SUBTLE,
                fg=C_TEXT_MUTED,
                highlightbackground=C_BORDER,
            )
            self.lbl_meta.configure(text="")
            return

        host = {"excel": "Excel", "word": "Word", "powerpoint": "PowerPoint"}[self._office_host()]
        fname = os.path.basename(self.output_path)
        if dirty:
            self._doc_pill.configure(
                text=f"{fname}  •  {host}  •  Unsaved",
                bg=C_WARNING_BG,
                fg=C_WARNING_TEXT,
                highlightbackground=C_WARNING_TEXT,
            )
        else:
            self._doc_pill.configure(
                text=f"{fname}  •  {host}  •  Saved",
                bg=C_SUCCESS_BG,
                fg=C_SUCCESS_TEXT,
                highlightbackground=C_SUCCESS_TEXT,
            )

        tabs = len([c for c in self.ribbon_model.children if c.node_type == "tab"])
        groups = sum(len([g for g in t.children if g.node_type == "group"]) for t in self.ribbon_model.children)
        ctrls = sum(len(g.children) for t in self.ribbon_model.children for g in t.children)
        self.lbl_meta.configure(text=f"{host}  •  {tabs} tab(s)  •  {groups} group(s)  •  {ctrls} control(s)")

    def _get_document_status_tooltip(self) -> str:
        if self.work_copy is None:
            return "Open an Office document (.xlsm, .docx, .pptx) to begin."
        lines = [f"File: {self.output_path}"]
        unsaved = self._unsaved_parts()
        if unsaved:
            lines.append("Unsaved changes: " + ", ".join(unsaved))
        elif self._last_saved_at:
            lines.append(f"All changes saved ({self._last_saved_at})")
        else:
            lines.append("No unsaved changes")
        return "\n".join(lines)

    def set_message(self, text: str, level: str = "idle", detail: str = "") -> None:
        self._message_detail = detail
        if hasattr(self, "lbl_status") and self.lbl_status.winfo_exists():
            self.lbl_status.configure(text=text, fg=self._MESSAGE_COLORS.get(level, C_TEXT_SECONDARY))

    # =========================================================================
    # SELECTION SYNC (RIBBON CANVAS <-> EXPLORER <-> INSPECTOR <-> VBA TAB)
    # =========================================================================
    def _on_explorer_selection(self, node: RibbonNode | None, special: str | None) -> None:
        # Update `selected_node` BEFORE flushing pending inline edits: PropertiesInspector commits
        # against its previous `_active_node`, while any triggered `explorer_pane.refresh()` reads
        # `studio.selected_node` so selection stays on the newly clicked row instead of snapping back.
        self.selected_node = node
        self._flush_inspector_edits()
        if node is not None:
            self.properties_inspector.refresh()
            self.ribbon_canvas.set_selected_key(self._selected_preview_key())
            if self.workspace_tabs.active_tab() == "vba":
                self.macro_pane.refresh(select=node)
            elif self.workspace_tabs.active_tab() == "icons":
                self.icons_pane._update_action_states()
        elif special in ("file", "document"):
            self.properties_inspector.set_file_selected(True)
            self.ribbon_canvas.set_selected_key(None)
            if self.workspace_tabs.active_tab() == "icons":
                self.icons_pane._update_action_states()
        elif special and special.startswith("preserved:"):
            self.properties_inspector.set_preserved_block(special.split(":", 1)[1])
            self.ribbon_canvas.set_selected_key(None)
            if self.workspace_tabs.active_tab() == "icons":
                self.icons_pane._update_action_states()
        else:
            self.properties_inspector.clear_selection()
            self.ribbon_canvas.set_selected_key(None)
            if self.workspace_tabs.active_tab() == "icons":
                self.icons_pane._update_action_states()

    def select_node_in_tree(self, node: RibbonNode) -> None:
        self.selected_node = node
        self._flush_inspector_edits()
        self.explorer_pane.select_node(node)
        self.properties_inspector.refresh()
        self.ribbon_canvas.set_selected_key(self._selected_preview_key())
        if self.workspace_tabs.active_tab() == "vba":
            self.macro_pane.refresh(select=node)
        elif self.workspace_tabs.active_tab() == "icons":
            self.icons_pane._update_action_states()

    def select_node_by_key(self, _tag: str, key: str) -> None:
        node = self._find_node_by_key(key)
        if node is not None:
            self.select_node_in_tree(node)

    def _find_node_by_key(self, key: str) -> RibbonNode | None:
        def walk(node: RibbonNode) -> RibbonNode | None:
            if key in (node.node_id, node.attributes.get("idQ"), node.attributes.get("idMso")):
                return node
            for ch in node.children:
                hit = walk(ch)
                if hit is not None:
                    return hit
            return None

        return walk(self.ribbon_model)

    def on_expand_all(self) -> None:
        self.explorer_pane.expand_all()

    def on_collapse_all(self) -> None:
        self.explorer_pane.collapse_all()

    # =========================================================================
    # PURE-MODEL UNDO / REDO & CLIPBOARD
    # =========================================================================
    def _push_tree_undo(self, label: str = "Edit") -> None:
        sel_id = self.selected_node.node_id if self.selected_node else ""
        self._tree_undo_stack.append(
            (self.ribbon_model.clone(), self._xml_namespace, dict(self.custom_icons), sel_id, label)
        )
        if len(self._tree_undo_stack) > 40:
            self._tree_undo_stack.pop(0)
        self._tree_redo_stack.clear()

    def on_tree_undo(self) -> bool:
        self._flush_inspector_edits()
        if not self._tree_undo_stack:
            self.set_message("Nothing to undo.", level="idle")
            return False
        cur_sel = self.selected_node.node_id if self.selected_node else ""
        prev_model, prev_ns, prev_icons, prev_sel, label = self._tree_undo_stack.pop()
        self._tree_redo_stack.append(
            (self.ribbon_model.clone(), self._xml_namespace, dict(self.custom_icons), cur_sel, label)
        )
        self.ribbon_model = prev_model
        self.custom_icons = dict(prev_icons)
        self._set_xml_schema_version(prev_ns)
        self.selected_node = self._find_node_by_key(prev_sel) if prev_sel else None
        self.notify_model_changed()
        self.set_message(f"Undid: {label}", level="idle")
        return True

    def on_tree_redo(self) -> bool:
        self._flush_inspector_edits()
        if not self._tree_redo_stack:
            self.set_message("Nothing to redo.", level="idle")
            return False
        cur_sel = self.selected_node.node_id if self.selected_node else ""
        next_model, next_ns, next_icons, next_sel, label = self._tree_redo_stack.pop()
        self._tree_undo_stack.append(
            (self.ribbon_model.clone(), self._xml_namespace, dict(self.custom_icons), cur_sel, label)
        )
        self.ribbon_model = next_model
        self.custom_icons = dict(next_icons)
        self._set_xml_schema_version(next_ns)
        self.selected_node = self._find_node_by_key(next_sel) if next_sel else None
        self.notify_model_changed()
        self.set_message(f"Redid: {label}", level="idle")
        return True

    def on_copy_node(self) -> bool:
        self._flush_inspector_edits()
        node = self.selected_node
        if not node or not node.parent:
            self.set_message("Select a node to copy.", level="warning")
            return False
        if node.node_type == "tab" and "idMso" in node.attributes:
            self.set_message("Built-in Office tabs cannot be copied.", level="warning")
            return False
        self._clipboard_node = node.clone(set())
        self.set_message(f"Copied {node_title(node.node_type)} '{node.display_text()}'.", level="idle")
        return True

    def on_paste_node(self) -> RibbonNode | None:
        self._flush_inspector_edits()
        src = self._clipboard_node
        if src is None or self.work_copy is None:
            return None
        if src.node_type == "tab" and "idMso" in src.attributes:
            return None
        used = self._collect_node_ids()
        cloned = src.clone(used)
        if cloned.node_type == "tab":
            parent = self.ribbon_model
            after = self._selected_ancestor("tab")
            idx = parent.children.index(after) + 1 if after in parent.children else None
        elif cloned.node_type == "group":
            parent = self._get_target_tab()
            if parent is None:
                return None
            after = self._selected_ancestor("group")
            idx = parent.children.index(after) + 1 if after in parent.children else None
        else:
            parent = self._get_target_group()
            if parent is None:
                return None
            idx = (
                parent.children.index(self.selected_node) + 1
                if self.selected_node in parent.children
                else None
            )
        self._push_tree_undo(f"Paste {node_title(cloned.node_type)}")
        parent.add_child(cloned, index=idx)
        self.selected_node = cloned
        self.notify_model_changed()
        self.set_message(f"Pasted {cloned.display_text()}", level="success")
        return cloned

    def on_duplicate_node(self) -> RibbonNode | None:
        self._flush_inspector_edits()
        node = self.selected_node
        if not node or not node.parent or (node.node_type == "tab" and "idMso" in node.attributes):
            return None
        self._push_tree_undo(f"Duplicate {node_title(node.node_type)}")
        cloned = node.clone(self._collect_node_ids())
        idx = node.parent.children.index(node) + 1
        node.parent.add_child(cloned, index=idx)
        self.selected_node = cloned
        self.notify_model_changed()
        self.set_message(f"Duplicated {node.display_text()}", level="success")
        return cloned

    # =========================================================================
    # VISUAL PROPERTY MUTATORS (CALLED BY INSPECTOR, EXPLORER & CANVAS)
    # =========================================================================
    def _collect_node_ids(self) -> set[str]:
        used: set[str] = set()

        def walk(n: RibbonNode) -> None:
            if n.node_type != "root" and n.node_id:
                used.add(n.node_id)
            for ch in n.children:
                walk(ch)

        walk(self.ribbon_model)
        return used

    def _next_unique_id(self, prefix: str, start: int = 1) -> str:
        used = self._collect_node_ids()
        idx = start
        while f"{prefix}_{idx}" in used:
            idx += 1
        return f"{prefix}_{idx}"

    def apply_node_label(self, node: RibbonNode, new_label: str) -> bool:
        clean = (new_label or "").strip()
        if clean == node.label:
            return True
        self._push_tree_undo(f"Rename {node_title(node.node_type)}")
        node.label = clean
        if clean:
            node.attributes.pop("getLabel", None)
        self.notify_model_changed()
        self.set_message(f"Updated label to '{clean}'", level="success")
        return True

    def apply_node_id(self, node: RibbonNode, new_id: str) -> bool:
        clean = (new_id or "").strip()
        if clean == node.node_id:
            return True
        if not clean or not RE_NODE_ID.match(clean):
            messagebox.showwarning(
                "Invalid Control ID",
                "Control ID must start with a letter or '_' and contain only letters, digits, and '_'.",
                parent=self,
            )
            return False
        used = self._collect_node_ids() - {node.node_id}
        if clean in used:
            messagebox.showerror("Duplicate ID", f"ID '{clean}' is already used by another control.", parent=self)
            return False
        self._push_tree_undo("Change Control ID")
        node.node_id = clean
        self.notify_model_changed()
        return True

    def apply_node_attr(self, node: RibbonNode, key: str, value: str) -> bool:
        clean = (value or "").strip()
        if node.attributes.get(key, "") == clean:
            return True
        self._push_tree_undo(f"Change {key}")
        if clean:
            node.attributes[key] = clean
        else:
            node.attributes.pop(key, None)
        self.notify_model_changed()
        return True

    def apply_node_icon_mso(self, node: RibbonNode, icon_name: str) -> bool:
        clean = (icon_name or "").strip()
        if not clean:
            return self.clear_node_icon(node)
        if node.attributes.get("imageMso") == clean and "image" not in node.attributes:
            return True
        self._push_tree_undo("Set Built-in Icon")
        node.attributes["imageMso"] = clean
        node.attributes.pop("image", None)
        self.notify_model_changed()
        self.set_message(f"Set icon to '{clean}'", level="success")
        return True

    def apply_node_custom_image(self, node: RibbonNode, icon_id: str) -> bool:
        clean = (icon_id or "").strip()
        if not clean:
            return self.clear_node_icon(node)
        if node.attributes.get("image") == clean and "imageMso" not in node.attributes:
            return True
        self._push_tree_undo("Set Custom PNG Icon")
        node.attributes["image"] = clean
        node.attributes.pop("imageMso", None)
        self.notify_model_changed()
        self.set_message(f"Set custom PNG icon '{clean}'", level="success")
        return True

    def clear_node_icon(self, node: RibbonNode) -> bool:
        if "imageMso" not in node.attributes and "image" not in node.attributes:
            return True
        self._push_tree_undo("Clear Icon")
        node.attributes.pop("imageMso", None)
        node.attributes.pop("image", None)
        self.notify_model_changed()
        self.set_message("Cleared icon.", level="idle")
        return True

    def apply_node_position(self, node: RibbonNode, attr: str | None, target: str) -> bool:
        clean_target = (target or "").strip()
        new_after = clean_target if attr == "insertAfterMso" and clean_target else ""
        new_before = clean_target if attr == "insertBeforeMso" and clean_target else ""
        if (
            node.attributes.get("insertAfterMso", "") == new_after
            and node.attributes.get("insertBeforeMso", "") == new_before
        ):
            return True
        self._push_tree_undo("Change Position")
        node.attributes.pop("insertAfterMso", None)
        node.attributes.pop("insertBeforeMso", None)
        if new_after:
            node.attributes["insertAfterMso"] = new_after
        elif new_before:
            node.attributes["insertBeforeMso"] = new_before
        self.notify_model_changed()
        return True

    def apply_node_macro(self, node: RibbonNode, macro_name: str) -> bool:
        attr_key = macro_attr_key(node.node_type)
        clean = (macro_name or "").strip()
        if clean and not RE_MACRO_VALID.match(clean):
            messagebox.showwarning(
                "Invalid Macro Name",
                f"'{clean}' is not a valid VBA macro name (e.g. RunReport or modMain.RunReport).",
                parent=self,
            )
            return False
        if node.attributes.get(attr_key, "") == clean:
            return True
        self._push_tree_undo("Assign Macro")
        if clean:
            node.attributes[attr_key] = clean
        else:
            node.attributes.pop(attr_key, None)
        self.notify_model_changed()
        return True

    def assign_macro(self, node: RibbonNode, macro_name: str) -> bool:
        return self.apply_node_macro(node, macro_name)

    def apply_callback_binding(self, node: RibbonNode, attr_name: str, macro_name: str) -> bool:
        """Unified Undo-safe mutator for any RibbonX callback (`onLoad`, `onAction`, `onChange`, `get*`)."""
        if attr_name == "onLoad":
            return self.apply_onload_callback(macro_name)
        if attr_name in ("onAction", "onChange"):
            return self.apply_node_macro(node, macro_name)
        return self.apply_node_dynamic_callback(node, attr_name, macro_name)

    def confirm_clear_macro(self, node: RibbonNode, parent=None) -> bool:
        attr_key = macro_attr_key(node.node_type)
        cur = (node.attributes.get(attr_key) or "").strip()
        if not cur:
            return False
        return bool(
            messagebox.askyesno(
                "Clear Macro",
                f"Remove macro '{cur}' from '{node.label or node.node_id}'?",
                icon="warning",
                parent=parent or self,
            )
        )

    def on_macro_manager_rescan(self) -> None:
        self.on_scan_vba()

    def apply_node_dynamic_callback(self, node: RibbonNode, attr: str, value: str) -> bool:
        clean = (value or "").strip()
        if clean and not RE_MACRO_VALID.match(clean):
            messagebox.showwarning(
                "Invalid Callback Name",
                f"'{clean}' is not a valid VBA callback name (e.g. GetEnabled or modMain.GetEnabled).",
                parent=self,
            )
            return False
        return self.apply_node_attr(node, attr, clean)

    def apply_onload_callback(self, value: str) -> bool:
        clean = (value or "").strip()
        if clean and not RE_MACRO_VALID.match(clean):
            messagebox.showwarning(
                "Invalid Callback Name",
                f"'{clean}' is not a valid VBA callback name (e.g. Ribbon_OnLoad).",
                parent=self,
            )
            return False
        if self.ribbon_model.attributes.get("onLoad", "") == clean:
            return True
        self._push_tree_undo("Set onLoad Callback")
        if clean:
            self.ribbon_model.attributes["onLoad"] = clean
        else:
            self.ribbon_model.attributes.pop("onLoad", None)
        self.notify_model_changed()
        return True

    def apply_start_from_scratch(self, enabled: bool) -> bool:
        rib_attrs = self.ribbon_model.preserved_blocks.get("ribbon_attribs", {})
        currently = rib_attrs.get("startFromScratch", "false").lower() == "true"
        if bool(enabled) == currently:
            return True
        self._push_tree_undo("Toggle Start From Scratch")
        rib_attrs = self.ribbon_model.preserved_blocks.setdefault("ribbon_attribs", {})
        if enabled:
            rib_attrs["startFromScratch"] = "true"
        else:
            rib_attrs.pop("startFromScratch", None)
        self.notify_model_changed()
        return True

    def builtin_tabs(self) -> list[tuple[str, str, list[tuple[str, str]]]]:
        return builtin_tab_choices(self._office_host())

    def builtin_groups_of(self, tab: RibbonNode | None) -> list[tuple[str, str]]:
        if tab is None:
            return []
        tab_mso = tab.attributes.get("idMso", "")
        for tid, _lbl, groups in self.builtin_tabs():
            if tid == tab_mso:
                return groups
        return []

    def register_custom_icon(self, icon_id: str, data: bytes) -> None:
        self.custom_icons[icon_id] = data

    def remove_custom_icon(self, icon_id: str) -> None:
        self.custom_icons.pop(icon_id, None)

    # =========================================================================
    # STRUCTURAL ACTIONS (ADD / RENAME / MOVE / DELETE / TEMPLATES)
    # =========================================================================
    def _selected_ancestor(self, node_type: str) -> RibbonNode | None:
        cur = self.selected_node
        while cur is not None:
            if cur.node_type == node_type:
                return cur
            cur = cur.parent
        return None

    def _get_target_tab(self) -> RibbonNode | None:
        tab = self._selected_ancestor("tab")
        if tab is not None:
            return tab
        return next((c for c in self.ribbon_model.children if c.node_type == "tab"), None)

    def _get_target_group(self) -> RibbonNode | None:
        grp = self._selected_ancestor("group")
        if grp is not None:
            return grp
        tab = self._get_target_tab()
        if tab is not None:
            return next((c for c in tab.children if c.node_type == "group"), None)
        return None

    def _on_canvas_add_group(self, tab_key: str) -> None:
        tab = self._find_node_by_key(tab_key) if tab_key else None
        if tab is not None and tab.node_type == "tab":
            self.selected_node = tab
            self.on_add_group()
        elif tab_key:
            # Clicked "+ Add Group" while viewing a built-in Office tab -> insert group into that built-in tab
            builtin_match = next((t for t in self.builtin_tabs() if t[0] == tab_key), None)
            if builtin_match is not None:
                self._add_group_into_builtin_tab(builtin_match[0], builtin_match[1])
                return
            self.on_add_group()
        else:
            self.on_add_group()

    def _on_canvas_add_control(self, group_key: str) -> None:
        grp = self._find_node_by_key(group_key) if group_key else None
        if grp is not None and grp.node_type == "group":
            self.selected_node = grp
        self.on_add_button()

    def on_add_tab(self, after: RibbonNode | None = None) -> None:
        if self.work_copy is None:
            return
        self._flush_inspector_edits()
        ans = prompt_label_id_dialog(
            self,
            "New Custom Tab",
            "tab",
            self._collect_node_ids(),
            positions=tab_position_choices(self.builtin_tabs()),
        )
        if not ans:
            return
        self._push_tree_undo("Add Custom Tab")
        tab = RibbonNode("tab", ans.node_id, ans.label)
        if ans.position:
            tab.attributes[ans.position[0]] = ans.position[1]
        grp_id = derive_node_id("group", "Main", self._collect_node_ids() | {tab.node_id}) or self._next_unique_id("grp")
        grp = RibbonNode("group", grp_id, "Main")
        tab.add_child(grp)
        idx = self.ribbon_model.children.index(after) + 1 if after in self.ribbon_model.children else None
        self.ribbon_model.add_child(tab, index=idx)
        self.selected_node = grp
        self.notify_model_changed()
        self.set_message(f"Added Tab '{tab.label}' with Group 'Main'.", level="success")

    def _add_group_into_builtin_tab(self, tab_mso: str, tab_label: str) -> None:
        self._flush_inspector_edits()
        existing = next(
            (c for c in self.ribbon_model.children if c.node_type == "tab" and c.attributes.get("idMso") == tab_mso),
            None,
        )
        groups = next((g for tid, _lbl, g in self.builtin_tabs() if tid == tab_mso), [])
        ans = prompt_label_id_dialog(
            self,
            f"Add Group to {tab_label}",
            "group",
            self._collect_node_ids(),
            positions=group_position_choices(groups),
        )
        if not ans:
            return
        self._push_tree_undo(f"Add Group in {tab_label}")
        if existing is None:
            existing = RibbonNode("tab", tab_mso, tab_label)
            existing.attributes["idMso"] = tab_mso
            self.ribbon_model.add_child(existing)
        grp = RibbonNode("group", ans.node_id, ans.label)
        if ans.position:
            grp.attributes[ans.position[0]] = ans.position[1]
        existing.add_child(grp)
        self.selected_node = grp
        self.notify_model_changed()
        self.set_message(f"Added Group '{grp.label}' to built-in Tab '{tab_label}'.", level="success")

    def on_add_builtin_group(self) -> None:
        if self.work_copy is None:
            return
        self._flush_inspector_edits()
        tabs = self.builtin_tabs()
        if not tabs:
            self.on_add_tab()
            return
        ans = prompt_label_id_dialog(
            self,
            "New Group in Built-in Tab",
            "group",
            self._collect_node_ids(),
            builtin_tabs=tabs,
        )
        if not ans:
            return
        tab_mso = ans.builtin_tab or tabs[0][0]
        tab_label = next((lbl for tid, lbl, _g in tabs if tid == tab_mso), tab_mso)
        existing = next(
            (c for c in self.ribbon_model.children if c.node_type == "tab" and c.attributes.get("idMso") == tab_mso),
            None,
        )
        self._push_tree_undo(f"Add Group in {tab_label}")
        if existing is None:
            existing = RibbonNode("tab", tab_mso, tab_label)
            existing.attributes["idMso"] = tab_mso
            self.ribbon_model.add_child(existing)
        grp = RibbonNode("group", ans.node_id, ans.label)
        if ans.position:
            grp.attributes[ans.position[0]] = ans.position[1]
        existing.add_child(grp)
        self.selected_node = grp
        self.notify_model_changed()
        self.set_message(f"Added Group '{grp.label}' to built-in Tab '{tab_label}'.", level="success")

    def on_add_group(self) -> None:
        if self.work_copy is None:
            return
        self._flush_inspector_edits()
        tab = self._get_target_tab()
        if tab is None:
            self.on_add_tab()
            return
        positions = (
            group_position_choices(self.builtin_groups_of(tab))
            if "idMso" in tab.attributes
            else None
        )
        ans = prompt_label_id_dialog(
            self,
            f"Add Group inside '{tab.label or tab.node_id}'",
            "group",
            self._collect_node_ids(),
            positions=positions,
        )
        if not ans:
            return
        self._push_tree_undo("Add Group")
        grp = RibbonNode("group", ans.node_id, ans.label)
        if ans.position:
            grp.attributes[ans.position[0]] = ans.position[1]
        tab.add_child(grp)
        self.selected_node = grp
        self.notify_model_changed()
        self.set_message(f"Added Group '{grp.label}'.", level="success")

    def _add_control(
        self,
        node_type: str,
        default_label: str,
        extra_attrs: dict | None = None,
        *,
        initial_children: list[RibbonNode] | None = None,
    ) -> RibbonNode | None:
        if self.work_copy is None:
            return None
        self._flush_inspector_edits()
        parent = (
            self.selected_node
            if self.selected_node is not None and self.selected_node.node_type == "menu"
            else self._get_target_group()
        )
        if parent is None:
            messagebox.showinfo("No Group", "Create a Tab and Group first before adding controls.", parent=self)
            return None
        if node_type in ("separator", "menuSeparator"):
            actual_type = "menuSeparator" if parent.node_type == "menu" else "separator"
            self._push_tree_undo("Add Separator")
            node = RibbonNode(actual_type, self._next_unique_id("sep"), "")
            parent.add_child(node)
            self.selected_node = node
            self.notify_model_changed()
            self.set_message("Added Separator.", level="success")
            return node

        ans = prompt_label_id_dialog(
            self,
            f"New {node_title(node_type)}",
            node_type,
            self._collect_node_ids(),
        )
        if not ans:
            return None
        self._push_tree_undo(f"Add {node_title(node_type)}")
        node = RibbonNode(node_type, ans.node_id, ans.label)
        if extra_attrs:
            node.attributes.update(extra_attrs)
        for ch in initial_children or ():
            node.add_child(ch)
        parent.add_child(node)
        self.selected_node = node
        self.notify_model_changed()
        self.set_message(f"Added {node_title(node_type)} '{node.label}'.", level="success")
        return node

    def on_add_button(self) -> None:
        self._add_control("button", "New Button", {"size": "large", "imageMso": "HappyFace"})

    def on_add_dropdown(self) -> None:
        self._add_control(
            "dropDown",
            "Options",
            initial_children=[RibbonNode("item", self._next_unique_id("it"), "Option 1")],
        )

    def on_add_editbox(self) -> None:
        self._add_control("editBox", "Input", {"sizeString": "WWWWWWWW"})

    def on_add_menu(self) -> None:
        self._add_control("menu", "More", {"size": "large", "imageMso": "RecordsRefreshRecords"})

    def on_add_separator(self) -> None:
        self._add_control("separator", "")

    def on_add_special_control(self, ctrl_type: str) -> None:
        extra = {"size": "normal", "imageMso": "HappyFace"} if ctrl_type == "toggleButton" else None
        self._add_control(ctrl_type, f"New {node_title(ctrl_type)}", extra)

    def on_apply_template(self, template_key: str) -> bool:
        if self.work_copy is None:
            return False
        self._flush_inspector_edits()
        entry = STARTER_TEMPLATES.get(template_key)
        if not entry:
            return False
        title, tpl_xml = entry
        if self._model_has_custom_ui():
            if not messagebox.askyesno(
                "Apply Starter Template",
                f"Replace the current Ribbon design with template '{title}'?",
                icon="warning",
                parent=self,
            ):
                return False
        new_model, errors = xml_to_model(tpl_xml)
        if errors:
            return False
        self._push_tree_undo(f"Apply Template '{title}'")
        self.ribbon_model = new_model
        self.selected_node = new_model.children[0] if new_model.children else None
        self.notify_model_changed()
        self.set_message(f"Applied starter template: {title}", level="success")
        return True

    def on_ctx_rename(self) -> None:
        self._flush_inspector_edits()
        node = self.selected_node
        if not node or (node.node_type == "tab" and "idMso" in node.attributes):
            return
        val = prompt_text_dialog(self, "Rename Label", "New Label:", initial_val=node.label)
        if val is not None:
            self.apply_node_label(node, val)

    def on_ctx_manage_items(self) -> None:
        self._flush_inspector_edits()
        node = self.selected_node
        if node is None or node.node_type != "dropDown":
            return
        before_ids = [(c.node_id, c.label) for c in node.children]
        snapshot = self.ribbon_model.clone()
        icons_snap = dict(self.custom_icons)
        undo_pushed = False

        def _on_items_changed() -> None:
            nonlocal undo_pushed
            if not undo_pushed:
                self._tree_undo_stack.append(
                    (snapshot, self._xml_namespace, icons_snap, node.node_id, "Manage DropDown Items")
                )
                if len(self._tree_undo_stack) > 40:
                    self._tree_undo_stack.pop(0)
                self._tree_redo_stack.clear()
                undo_pushed = True
            self.notify_model_changed()

        dlg = DropdownItemsDialog(self, node, on_update=_on_items_changed)
        self.wait_window(dlg)
        if not undo_pushed and [(c.node_id, c.label) for c in node.children] != before_ids:
            _on_items_changed()

    def on_ctx_open_icon_picker(self) -> None:
        self._flush_inspector_edits()
        node = self.selected_node
        if node is None:
            return
        cur = node.attributes.get("imageMso", "")
        dlg = IconPickerDialog(self, current_icon=cur)
        self.wait_window(dlg)
        chosen = getattr(dlg, "selected_icon", None)
        if chosen and chosen != cur:
            self.apply_node_icon_mso(node, chosen)

    def on_open_custom_icons(self) -> None:
        self.workspace_tabs.select_tab("icons")
        self.icons_pane.refresh()

    def open_macro_manager(
        self, node: RibbonNode | None = None, *, attr_name: str | None = None
    ) -> None:
        self.workspace_tabs.select_tab("vba")
        self.macro_pane.refresh(select=node or self.selected_node, select_attr=attr_name)

    def on_ctx_delete(self) -> None:
        self._flush_inspector_edits()
        node = self.selected_node
        if not node or not node.parent:
            return
        self._push_tree_undo(f"Delete {node_title(node.node_type)}")
        parent = node.parent
        parent.remove_child(node)
        self.selected_node = parent if parent.node_type != "root" else None
        self.notify_model_changed()
        self.set_message(f"Deleted {node.display_text()}.", level="idle")

    def _move_selected(self, delta: int) -> None:
        self._flush_inspector_edits()
        node = self.selected_node
        if not node or not node.parent:
            return
        siblings = node.parent.children
        idx = siblings.index(node)
        target = idx + delta
        if not (0 <= target < len(siblings)):
            return
        self._push_tree_undo("Reorder")
        siblings[idx], siblings[target] = siblings[target], siblings[idx]
        self.notify_model_changed()

    def on_move_up(self) -> None:
        self._move_selected(-1)

    def on_move_down(self) -> None:
        self._move_selected(1)

    def reorder_sibling_node(self, src: RibbonNode, tgt: RibbonNode) -> None:
        if src.parent is None or src.parent is not tgt.parent or src is tgt:
            return
        siblings = src.parent.children
        src_idx = siblings.index(src)
        tgt_idx = siblings.index(tgt)
        if src_idx == tgt_idx:
            return
        self._push_tree_undo("Reorder")
        siblings.pop(src_idx)
        siblings.insert(tgt_idx, src)
        self.selected_node = src
        self.notify_model_changed()

    # =========================================================================
    # SCHEMA COMPATIBILITY & XML EXCHANGE (IMPORT / EXPORT / COPY ONLY)
    # =========================================================================
    def _xml_part_package_path(self) -> str:
        return CUSTOM_UI_07_PATH if self._xml_namespace == OFFICE_2007_NS else CUSTOM_UI_14_PATH

    def _detect_xml_schema_version(self, xml_text: str, xml_path: str | None = None) -> str:
        if OFFICE_2010_NS in xml_text:
            return OFFICE_2010_NS
        if OFFICE_2007_NS in xml_text or xml_path == CUSTOM_UI_07_PATH:
            return OFFICE_2007_NS
        return self._xml_namespace if not xml_text.strip() else OFFICE_2010_NS

    def _set_xml_schema_version(self, namespace: str) -> None:
        is_2007 = namespace == OFFICE_2007_NS
        self._xml_namespace = OFFICE_2007_NS if is_2007 else OFFICE_2010_NS
        self._xml_part_label = "customUI.xml" if is_2007 else "customUI14.xml"

    def on_switch_xml_version(self, target_ns: str | None = None) -> bool:
        ns = OFFICE_2007_NS if target_ns == OFFICE_2007_NS else OFFICE_2010_NS
        if ns == self._xml_namespace:
            return True
        target_label = "Office 2007 (customUI.xml)" if ns == OFFICE_2007_NS else "Office 2010+ (customUI14.xml)"
        if not messagebox.askyesno(
            "Change Compatibility Version",
            f"Switch Ribbon compatibility target to {target_label}?",
            icon="warning",
            parent=self,
        ):
            return False
        self._push_tree_undo("Change Compatibility Version")
        self._set_xml_schema_version(ns)
        self.notify_model_changed()
        self.set_message(f"Switched compatibility target to {target_label}.", level="success")
        return True

    def _apply_imported_xml(self, raw_xml: str) -> bool:
        text = (raw_xml or "").strip()
        if not text:
            messagebox.showwarning("Empty XML", "The selected XML file is empty.", parent=self)
            return False
        issues = validate_ribbon_xml(text)
        if any("[Syntax Error]" in msg or "[Structure]" in msg for msg in issues):
            messagebox.showerror("Invalid XML", "\n\n".join(issues), parent=self)
            return False
        new_model, errors = xml_to_model(text)
        if errors:
            messagebox.showerror("Import Error", "\n".join(errors), parent=self)
            return False
        self._push_tree_undo("Import XML")
        self._set_xml_schema_version(self._detect_xml_schema_version(text))
        self.ribbon_model = new_model
        self.selected_node = new_model.children[0] if new_model.children else None
        self.notify_model_changed()
        self.set_message("Imported CustomUI XML into Visual Studio.", level="success")
        return True

    def on_import_xml_file(self) -> bool:
        if self.work_copy is None:
            messagebox.showwarning("No Office Document", "Open an Office document before importing XML.", parent=self)
            return False
        self._flush_inspector_edits()
        path = filedialog.askopenfilename(
            parent=self,
            title="Import Ribbon XML File",
            filetypes=[("XML Files (*.xml)", "*.xml"), ("All Files (*.*)", "*.*")],
        )
        if not path:
            return False
        try:
            with open(path, "r", encoding="utf-8-sig") as fh:
                raw = fh.read()
        except OSError as exc:
            messagebox.showerror("Import Error", f"Failed to read XML file:\n{exc}", parent=self)
            return False
        return self._apply_imported_xml(raw)

    def on_export_xml_file(self) -> bool:
        self._flush_inspector_edits()
        xml_text = self._serialize_current_xml().strip()
        if not xml_text:
            messagebox.showwarning("No Ribbon Design", "There is no Ribbon design to export yet.", parent=self)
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
            with open(dest, "w", encoding="utf-8") as fh:
                fh.write(xml_text + "\n")
            self.set_message(f"Exported XML: {os.path.basename(dest)}", level="success")
            return True
        except OSError as exc:
            messagebox.showerror("Export Error", f"Failed to write XML file:\n{exc}", parent=self)
            return False

    def on_copy_xml(self) -> None:
        self._flush_inspector_edits()
        xml_text = self._serialize_current_xml().strip()
        if not xml_text:
            self.set_message("No Ribbon design to copy.", level="warning")
            return
        self.clipboard_clear()
        self.clipboard_append(xml_text)
        self.set_message("Copied CustomUI XML to clipboard.", level="success")

    # =========================================================================
    # VBA COM SCANNING & CALLBACK STUBS
    # =========================================================================
    def _active_work_path(self) -> str:
        return self.work_copy.path if self.work_copy is not None else ""

    def _get_cached_vba_snapshot_for_active_file(self) -> VbaProjectSnapshot | None:
        return self.vba_snapshot

    def _on_vba_modified(self) -> None:
        self._vba_dirty = True
        self._refresh_document_status()

    def _on_vba_snapshot_updated(self, snapshot: VbaProjectSnapshot) -> None:
        self.vba_snapshot = snapshot
        self._vba_scan_error = None
        self.notify_model_changed()

    def _is_vba_busy(self) -> bool:
        return self._vba_scanning or self.macro_pane.is_writing_vba()

    def _ensure_vba_idle(self, verb: str) -> bool:
        if self._is_vba_busy():
            messagebox.showwarning(
                "VBA Operation In Progress",
                f"Please wait until the active VBA operation finishes before trying to {verb}.",
                parent=self,
            )
            return False
        return True

    def on_scan_vba(self) -> None:
        path = self._active_work_path()
        if not path or not os.path.exists(path):
            messagebox.showinfo("No Document", "Open a macro-enabled Office file first.", parent=self)
            return
        if not self._ensure_vba_idle("scan VBA"):
            return
        self._vba_scanning = True
        self._vba_scan_error = None
        self.macro_pane.refresh(select=self.selected_node)
        self.set_message("Scanning VBA project via Office COM...", level="active")

        def _done(snap: VbaProjectSnapshot) -> None:
            self._vba_scanning = False
            self._on_vba_snapshot_updated(snap)
            self.set_message(
                f"VBA scan complete: {len(snap.modules)} module(s), {len(snap.all_procedures)} procedure(s).",
                level="success",
            )

        def _err(exc: Exception) -> None:
            self._vba_scanning = False
            self._vba_scan_error = str(exc)
            self.macro_pane.refresh(select=self.selected_node)
            self.set_message("VBA scan failed.", level="error", detail=str(exc))
            show_vba_scan_error(self, exc)

        run_vba_scan_async(self, path, read_vba_project_com, on_success=_done, on_error=_err)

    def on_generate_all_vba(self) -> None:
        self._flush_inspector_edits()
        code = generate_vba_code(self.ribbon_model)
        show_vba_stub_dialog(
            self,
            code,
            node_label="All Ribbon Callbacks",
            on_open_macro_manager=lambda: self.open_macro_manager(),
        )

    # =========================================================================
    # OFFICE DOCUMENT I/O (WORKING COPY, SAVE, SAVE AS, TEST IN OFFICE)
    # =========================================================================
    def _confirm_leave_document(self, action: str) -> bool:
        self._flush_inspector_edits()
        if self.work_copy is None or not self.is_dirty():
            return True
        ans = messagebox.askyesnocancel(
            "Unsaved Changes",
            f"Save changes to '{os.path.basename(self.output_path)}' before {action}?",
            icon="warning",
            parent=self,
        )
        if ans is None:
            return False
        if ans:
            return self.on_save()
        return True

    def _attach_document(self, path: str) -> bool:
        if not self._ensure_vba_idle("open another file"):
            return False
        reuse_existing = False
        leftover = find_leftover_work_copy(path)
        if leftover is not None:
            if messagebox.askyesno(
                "Recover Unsaved Session?",
                f"Found a leftover working copy for '{os.path.basename(path)}' from a previous session.\n\n"
                "Recover it (Yes), or start fresh from the saved file on disk (No)?",
                icon="warning",
                parent=self,
            ):
                reuse_existing = True
        try:
            if office_doc_has_unsaved_changes(path):
                messagebox.showwarning(
                    "Unsaved Changes in Office",
                    f"'{os.path.basename(path)}' is open in Microsoft Office with unsaved changes.\n\n"
                    "Save and close it in Office before saving changes from Ribbon Studio.",
                    parent=self,
                )
        except Exception:
            pass

        old_copy = self.work_copy
        try:
            new_copy = create_work_copy(path, reuse_existing=reuse_existing)
        except Exception as exc:
            messagebox.showerror("Open Error", f"Could not create safe working copy:\n{exc}", parent=self)
            return False
        self.work_copy = new_copy
        self.output_path = path
        self._last_saved_at = ""
        self.vba_snapshot = None
        self._vba_scan_error = None
        self._vba_dirty = reuse_existing
        if old_copy is not None and old_copy.path != new_copy.path:
            old_copy.discard()
        return True

    def _reset_document_state(self) -> None:
        """Discard any active working copy and reset all document-scoped state cleanly."""
        if self.work_copy is not None:
            self.work_copy.discard()
            self.work_copy = None
        self.output_path = ""
        self._last_saved_at = ""
        self._detected_host = None
        self._detected_macro_enabled = None
        self.vba_snapshot = None
        self._vba_scan_error = None
        self._vba_dirty = False
        self.custom_icons.clear()
        self._tree_undo_stack.clear()
        self._tree_redo_stack.clear()
        self.ribbon_model = RibbonNode("root", "customUI")
        self.selected_node = None
        self.explorer_pane.clear_filter(refresh=False)
        self.properties_inspector.clear_selection(refresh=False)
        self.notify_model_changed()

    def on_open_file(self) -> None:
        if not self._confirm_leave_document("opening another file"):
            return
        path = filedialog.askopenfilename(
            parent=self,
            title="Open Office Document",
            filetypes=[
                (
                    "Microsoft Office Files",
                    "*.xlsm *.xlsx *.xlam *.xltx *.xltm *.docm *.docx *.dotm *.dotx *.pptm *.pptx *.ppam *.potm *.potx",
                ),
                ("All Files (*.*)", "*.*"),
            ],
        )
        if path:
            self.load_office_file(path)

    def _open_recent_file(self, path: str) -> None:
        if not os.path.isfile(path):
            messagebox.showwarning("File Not Found", f"File no longer exists:\n{path}", parent=self)
            return
        if self._confirm_leave_document("opening another file"):
            self.load_office_file(path)

    def load_office_file(self, path: str) -> None:
        filename = os.path.basename(path)
        if not self._attach_document(path):
            return

        self._tree_undo_stack.clear()
        self._tree_redo_stack.clear()
        self._detected_host = None
        self._detected_macro_enabled = None
        self.explorer_pane.clear_filter(refresh=False)
        self.properties_inspector.clear_selection(refresh=False)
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
            for img_id, raw_img in pkg.custom_images.items():
                self.register_custom_icon(img_id, raw_img)

            if pkg.xml_path and pkg.xml_content.strip():
                self._set_xml_schema_version(self._detect_xml_schema_version(pkg.xml_content, pkg.xml_path))
                new_model, errors = xml_to_model(pkg.xml_content)
                if errors:
                    detail = "\n".join(errors[:6])
                    self._reset_document_state()
                    self.set_message("Invalid Custom UI XML in document.", level="error", detail=detail)
                    messagebox.showerror(
                        "Invalid Custom UI XML",
                        f"'{filename}' contains malformed Ribbon XML ({pkg.xml_path}) and was not opened "
                        f"to prevent overwriting your existing Ribbon:\n\n{detail}",
                        parent=self,
                    )
                    return
                self.ribbon_model = new_model
                self.selected_node = new_model.children[0] if new_model.children else None
                self.notify_model_changed()
                self._mark_saved_state()
                self.set_message(
                    f"Loaded {filename} ({len(new_model.children)} tab(s), {len(self.custom_icons)} custom icon(s))",
                    level="success",
                    detail=f"File: {path}",
                )
            else:
                self.ribbon_model = RibbonNode("root", "customUI")
                self.selected_node = None
                self.notify_model_changed()
                # Auto-select Document & Ribbon Settings so the right workspace is useful immediately
                self.properties_inspector.set_file_selected(True)
                self._mark_saved_state()
                self.set_message(f"Loaded {filename} (No Custom Ribbon yet)", level="idle", detail=f"File: {path}")
        except Exception as exc:
            self._reset_document_state()
            self.set_message("Error loading Office document.", level="error", detail=str(exc))
            messagebox.showerror("Open Error", f"Failed to read Office document:\n{exc}", parent=self)

    def on_remove_custom_ui(self) -> None:
        if self.work_copy is None:
            return
        if not messagebox.askyesno(
            "Remove Custom UI",
            "Remove the entire Custom Ribbon design and custom PNG icons from this document?\n\n"
            "Changes are applied when you click Save.",
            icon="warning",
            parent=self,
        ):
            return
        self._push_tree_undo("Remove Custom UI")
        self.ribbon_model = RibbonNode("root", "customUI")
        self.selected_node = None
        self.custom_icons.clear()
        self.notify_model_changed()
        self.set_message("Custom UI cleared — click Save to apply.", level="warning")

    def _confirm_model_for_save(self) -> bool:
        if not self._model_has_custom_ui():
            return messagebox.askyesno(
                "Save Without Custom Ribbon?",
                "The Ribbon design is empty.\n\nSave the document with ALL Custom UI removed?",
                icon="warning",
                parent=self,
            )
        issues = validate_ribbon_model(self.ribbon_model, self.custom_icons)
        critical = [m for m in issues if any(k in m for k in ("[Duplicate ID]", "[Invalid ID]", "[Schema]"))]
        if critical:
            messagebox.showerror("Cannot Save", "Fix these issues before saving:\n\n" + "\n\n".join(critical), parent=self)
            return False
        warnings = [m for m in issues if m not in critical]
        if warnings:
            return bool(
                messagebox.askyesno(
                    "Save With Warnings?",
                    "Some controls may not work as expected:\n\n" + "\n\n".join(warnings) + "\n\nSave anyway?",
                    icon="warning",
                    parent=self,
                )
            )
        return True

    def _prepare_for_save(self) -> tuple[str, str] | None:
        if not self._ensure_vba_idle("save"):
            return None
        work_path = self._active_work_path()
        if not work_path or self.work_copy is None:
            messagebox.showwarning("No Office Document", "Please open an Office document first.", parent=self)
            return None
        self._flush_inspector_edits()
        if not self._confirm_model_for_save():
            return None
        return work_path, self._serialize_current_xml().strip()

    def _write_ribbon_package(self, work_path: str, dest: str, xml_code: str, action_label: str) -> bool:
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
        except PermissionError as exc:
            self.set_message(f"{action_label} failed: file is open or read-only.", level="error", detail=str(exc))
            messagebox.showerror("File in Use", str(exc), parent=self)
            return False
        except Exception as exc:
            self.set_message(f"{action_label} failed.", level="error", detail=str(exc))
            messagebox.showerror(f"{action_label} Error", f"An error occurred while saving:\n{exc}", parent=self)
            return False

    def _complete_save_state(self, dest: str, action_label: str) -> None:
        current_src = self.work_copy.source_path if self.work_copy is not None else ""
        same_target = bool(
            current_src and os.path.normcase(os.path.abspath(dest)) == os.path.normcase(os.path.abspath(current_src))
        )
        if same_target and self.work_copy is not None:
            self.work_copy.acknowledge_source()
        else:
            old_copy = self.work_copy
            new_copy = create_work_copy(dest)
            self.work_copy = new_copy
            self.output_path = dest
            add_recent_file(dest)
            if old_copy is not None and old_copy.path != new_copy.path:
                old_copy.discard()
        self._last_saved_at = time.strftime("%H:%M")
        self._mark_saved_state()
        self.set_message(f"{action_label}: {os.path.basename(dest)}", level="success", detail=f"Saved to: {dest}")

    def on_save(self) -> bool:
        prepared = self._prepare_for_save()
        if prepared is None or self.work_copy is None:
            return False
        work_path, xml_code = prepared
        dest = self.output_path or self.work_copy.source_path
        if os.path.exists(dest):
            create_session_backup(dest)
        if not self._write_ribbon_package(work_path, dest, xml_code, "Save"):
            return False
        self._complete_save_state(dest, "Saved")
        return True

    def on_save_as(self) -> bool:
        prepared = self._prepare_for_save()
        if prepared is None or self.work_copy is None:
            return False
        work_path, xml_code = prepared
        src = self.work_copy.source_path
        ext = os.path.splitext(src)[1].lower()
        dest = filedialog.asksaveasfilename(
            parent=self,
            initialdir=os.path.dirname(src),
            initialfile=os.path.basename(src),
            defaultextension=ext,
            filetypes=[(f"Office Document (*{ext})", f"*{ext}")],
        )
        if not dest:
            return False
        if os.path.splitext(dest)[1].lower() != ext:
            messagebox.showerror("Invalid Format", f"The file extension must remain '{ext}'.", parent=self)
            return False
        if os.path.exists(dest):
            create_session_backup(dest)
        if not self._write_ribbon_package(work_path, dest, xml_code, "Save As"):
            return False
        self._complete_save_state(dest, "Saved As")
        return True

    def on_test_in_office(self) -> bool:
        if self.work_copy is None:
            return False
        self._flush_inspector_edits()
        if self.is_dirty():
            if not self.on_save():
                return False
        try:
            launch_document_in_office(self.output_path)
            self.set_message(f"Launched {os.path.basename(self.output_path)} in Office.", level="success")
            return True
        except Exception as exc:
            messagebox.showerror("Launch Error", str(exc), parent=self)
            return False

    def on_restore_backup(self) -> bool:
        if self.work_copy is None:
            return False
        if not self._ensure_vba_idle("restore a backup"):
            return False
        backups = list_session_backups(self.work_copy.source_path)
        if not backups:
            messagebox.showinfo("No Backups", "No session backups found for this document.", parent=self)
            return False
        latest = backups[0]
        is_open, app_hint = check_file_open_by_other_app(self.output_path)
        if is_open:
            messagebox.showerror(
                "File in Use",
                f"'{os.path.basename(self.output_path)}' is currently open in {app_hint}.\n"
                "Please close it before restoring a backup.",
                parent=self,
            )
            return False
        try:
            verify_office_package(latest)
        except Exception as exc:
            messagebox.showerror("Invalid Backup", f"Backup failed integrity check:\n{exc}", parent=self)
            return False
        if not messagebox.askyesno(
            "Restore Session Backup",
            f"Restore the latest backup:\n{os.path.basename(latest)}\ninto '{os.path.basename(self.output_path)}'?",
            icon="warning",
            parent=self,
        ):
            return False
        try:
            if os.path.exists(self.output_path):
                create_session_backup(self.output_path, tag="pre_restore", force=True)
            atomic_copy_file(latest, self.output_path, protect=(self.work_copy.path,))
            self.load_office_file(self.output_path)
            self.set_message("Restored document from session backup.", level="success")
            return True
        except Exception as exc:
            messagebox.showerror("Restore Error", str(exc), parent=self)
            return False

    def on_close_document(self) -> None:
        if not self._ensure_vba_idle("close the document"):
            return
        if not self._confirm_leave_document("closing the document"):
            return
        self._reset_document_state()
        self.set_message("Closed document.", level="idle")

    def on_close_request(self) -> None:
        if not self._ensure_vba_idle("exit"):
            return
        if not self._confirm_leave_document("exiting"):
            return
        self.destroy()

    def destroy(self) -> None:
        for attr in ("_split_after_id", "_initial_load_after_id"):
            job = getattr(self, attr, None)
            if job is not None:
                try:
                    self.after_cancel(job)
                except tk.TclError:
                    pass
                setattr(self, attr, None)
        if self.work_copy is not None:
            try:
                self.work_copy.discard()
            except Exception:
                pass
            self.work_copy = None
        super().destroy()
