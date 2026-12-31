"""
Compact Tree-First Easy Ribbon Designer main window (`EasyRibbonDesigner`).

Pure Python Standard Library (Tkinter / ttk) — no Live Preview, no custom widget engine,
no COM dependencies. Focused on fast hierarchical editing and safe OpenXML packaging.
"""

from __future__ import annotations

import ctypes
import hashlib
import os
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

from ..config import (
    C_BORDER,
    C_DANGER,
    C_FOCUS,
    C_PRIMARY,
    C_SELECT_BG,
    C_SUCCESS,
    C_SURFACE_CODE,
    C_TEXT,
    C_TEXT_MUTED,
    C_TEXT_SECONDARY,
    FONT_CODE,
    FONT_UI,
    FONT_UI_SMALL,
    __app_name__,
    __version__,
    add_recent_file,
    clear_recent_files,
    get_recent_files,
    get_window_layout,
    load_user_settings,
    resource_path,
    save_user_settings,
    save_window_size,
)
from ..constants import (
    COMMON_BUILTIN_TABS,
    CUSTOM_UI_07_PATH,
    CUSTOM_UI_14_PATH,
    EXCEL_BUILTIN_RIBBON,
    OFFICE_2007_NS,
    OFFICE_2010_NS,
    STARTER_TEMPLATES,
)
from ..core import (
    check_file_open_by_other_app,
    clean_office_package,
    create_backup_file,
    generate_callback_stub,
    generate_dynamic_callback_stub,
    generate_vba_code,
    inject_office_package,
    model_to_xml,
    read_office_package,
    validate_ribbon_model,
    validate_ribbon_xml,
    xml_to_model,
)
from ..models import ID_PREFIXES, RE_NODE_ID, RibbonNode, derive_node_id, node_title
from ..tk_runtime import prepare_tk_runtime
from .native_dialog import ask_checkbox_win32, ask_choice_win32, ask_text_win32
from .native_popup import Popup
from .native_menu_icons import install_menu_icons
from .prop_pane import PropPane
from .tree_pane import TreePane

try:
    from .vba_event_pane import (
        VbaEventPane,
        allowed_events_for_node as _allowed_events_for_node,
        event_tree_display as _event_tree_display,
        event_tree_tag as _event_tree_tag,
        list_node_events as _list_node_events,
        node_attr_macro as _node_attr_macro,
    )
except ImportError:
    VbaEventPane = None
    _allowed_events_for_node = None
    _event_tree_display = None
    _event_tree_tag = None
    _list_node_events = None
    _node_attr_macro = None

# Schema-valid child control types per container (customUI14.xsd)
_CONTAINER_ALLOWED_CHILDREN: dict[str, frozenset[str]] = {
    "group": frozenset(
        {
            "button",
            "toggleButton",
            "checkBox",
            "dropDown",
            "comboBox",
            "editBox",
            "menu",
            "splitButton",
            "separator",
            "box",
            "buttonGroup",
            "gallery",
            "labelControl",
            "dynamicMenu",
            "dialogBoxLauncher",
        }
    ),
    "menu": frozenset(
        {
            "button",
            "toggleButton",
            "checkBox",
            "menu",
            "splitButton",
            "dynamicMenu",
            "gallery",
            "menuSeparator",
        }
    ),
    "buttonGroup": frozenset(
        {"button", "toggleButton", "menu", "splitButton", "dynamicMenu", "gallery"}
    ),
    "box": frozenset(
        {
            "button",
            "toggleButton",
            "checkBox",
            "dropDown",
            "comboBox",
            "editBox",
            "menu",
            "splitButton",
            "box",
            "buttonGroup",
            "gallery",
            "labelControl",
            "dynamicMenu",
        }
    ),
    "dropDown": frozenset({"item"}),
    "comboBox": frozenset({"item"}),
    "gallery": frozenset({"item", "button"}),
}

_OFFICE_FILETYPES = [
    (
        "Office Documents",
        "*.xlsm *.xlsx *.xlam *.docm *.docx *.dotm *.pptm *.pptx *.ppam",
    ),
    ("Excel Files", "*.xlsm *.xlsx *.xlam"),
    ("Word Files", "*.docm *.docx *.dotm"),
    ("PowerPoint Files", "*.pptm *.pptx *.ppam"),
    ("All Files", "*.*"),
]


class VbaSettingsDialog(simpledialog.Dialog):
    def body(self, master):
        self.enabled = tk.BooleanVar(self, value=self.parent.auto_scan_vba.get())
        option = ttk.Checkbutton(master, text="Auto Scan VBA on Open", variable=self.enabled)
        option.pack(anchor="w", padx=12, pady=(12, 4))
        ttk.Label(master, text="Scan for VBA macros when opening a macro-enabled file.").pack(
            anchor="w", padx=12, pady=(0, 8))
        return option

    def apply(self):
        self.result = self.enabled.get()


class EasyRibbonDesigner(tk.Tk):
    """Lightweight Tree-First Office Ribbon Designer main window."""

    def __init__(self, initial_file: str | None = None) -> None:
        prepare_tk_runtime()
        super().__init__()
        self.withdraw()
        self.title(f"{__app_name__} v{__version__}")

        # Document & model state
        self.file_path: str = ""
        self.detected_host: str | None = None
        self.is_macro_enabled: bool | None = None
        self.ribbon_model: RibbonNode = RibbonNode("root", "customUI")
        self.selected_node: RibbonNode | None = self.ribbon_model
        self.selected_event: tuple[RibbonNode, str] | None = None
        self.xml_namespace: str = OFFICE_2010_NS
        self.custom_icons: dict[str, bytes] = {}
        self._icon_hash_cache: dict[str, tuple[bytes, bytes]] = {}
        self._backed_up_paths: set[str] = set()
        self._viewers: dict[str, tuple[tk.Toplevel, tk.Text]] = {}
        self.auto_scan_vba = tk.BooleanVar(value=load_user_settings().get("auto_scan_vba", False) is True)
        self._auto_scan_generation = 0
        saved_size, self._pending_sash_ratio = get_window_layout()

        # Undo / Redo / Clipboard
        self._undo_stack: list[tuple[RibbonNode, str, dict[str, bytes]]] = []
        self._redo_stack: list[tuple[RibbonNode, str, dict[str, bytes]]] = []
        self._clipboard_node: RibbonNode | None = None
        self._saved_signature = self._design_signature()

        self._init_style()
        self._build_menubar()
        self._build_ui()
        self._bind_shortcuts()

        self.protocol("WM_DELETE_WINDOW", self.on_close_request)
        # Populate initial tree/inspector/status while still withdrawn so the window renders in one clean frame
        self._refresh_all()
        self.set_status("Ready — Open an Office file or use Insert ▸ Load Template.")

        # Center the default window and restore saved sizes within the screen.
        self.update_idletasks()
        min_left, min_right = self._pane_min_widths()
        min_win_w = min_left + min_right + 10
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        if saved_size is not None:
            w = max(min_win_w, min(saved_size[0], max(min_win_w, int(sw * 0.95))))
            h = max(420, min(saved_size[1], max(420, int(sh * 0.95))))
        else:
            w = max(min_win_w, min(1080, int(sw * 0.92)))
            h = max(420, min(700, int(sh * 0.92)))
        x = max(0, (sw - w) // 2)
        y = max(0, (sh - h) // 2)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(min_win_w, 420)
        self._set_app_icon()
        self.deiconify()
        self._menu_icons = install_menu_icons(self, self.nametowidget(self.cget("menu")))

        if initial_file and os.path.isfile(initial_file):
            self.after_idle(lambda p=initial_file: self.load_office_file(p))

    @property
    def xml_part_label(self) -> str:
        return "customUI.xml" if self.xml_namespace == OFFICE_2007_NS else "customUI14.xml"

    @property
    def xml_part_path(self) -> str:
        return CUSTOM_UI_07_PATH if self.xml_namespace == OFFICE_2007_NS else CUSTOM_UI_14_PATH

    # ------------------------------------------------------------------ styling & layout
    def _set_app_icon(self) -> None:
        ico = resource_path("assets/app.ico")
        if os.path.exists(ico):
            try:
                self.iconbitmap(default=ico)
            except tk.TclError:
                pass

    def _virtual_screen_bounds(self) -> tuple[int, int, int, int]:
        """Return `(vx, vy, vw, vh)` covering all monitors on Windows (fallback to primary screen)."""
        try:
            user32 = ctypes.windll.user32
            vx = int(user32.GetSystemMetrics(76))  # SM_XVIRTUALSCREEN
            vy = int(user32.GetSystemMetrics(77))  # SM_YVIRTUALSCREEN
            vw = int(user32.GetSystemMetrics(78))  # SM_CXVIRTUALSCREEN
            vh = int(user32.GetSystemMetrics(79))  # SM_CYVIRTUALSCREEN
            if vw > 0 and vh > 0:
                return vx, vy, vw, vh
        except Exception:
            pass
        return 0, 0, self.winfo_screenwidth(), self.winfo_screenheight()

    def _center_dialog(
        self,
        dlg: tk.Toplevel,
        width: int | None = None,
        height: int | None = None,
        *,
        modal: bool = False,
    ) -> None:
        """Center `dlg` over the main window (clamped to virtual desktop) without (0, 0) flicker."""
        self.update_idletasks()
        dlg.update_idletasks()

        w = width or dlg.winfo_reqwidth()
        h = height or dlg.winfo_reqheight()

        px, py = self.winfo_x(), self.winfo_y()
        pw, ph = self.winfo_width(), self.winfo_height()
        if pw <= 1 or ph <= 1:
            pw, ph = self.winfo_reqwidth(), self.winfo_reqheight()

        x = px + (pw - w) // 2
        y = py + (ph - h) // 2

        vx, vy, vw, vh = self._virtual_screen_bounds()
        x = max(vx, min(x, vx + vw - w))
        y = max(vy, min(y, vy + vh - h))

        if self.winfo_viewable():
            dlg.transient(self)
        dlg.geometry(f"{w}x{h}+{x}+{y}")
        dlg.deiconify()
        if modal:
            dlg.grab_set()

    def ask_text(
        self,
        title: str,
        prompt: str,
        *,
        initialvalue: str = "",
    ) -> str | None:
        """Show a native modal text-input dialog (Win32 ComCtl32 v6 on Windows, ttk fallback elsewhere)."""
        handled, value = ask_text_win32(self, title, prompt, initialvalue=initialvalue)
        if handled:
            return value
        return self._ask_text_ttk(title, prompt, initialvalue=initialvalue)

    def _ask_text_ttk(
        self,
        title: str,
        prompt: str,
        *,
        initialvalue: str = "",
    ) -> str | None:
        """Fallback native ttk modal text-input dialog centered over the main window."""
        dlg = tk.Toplevel(self)
        dlg.withdraw()
        dlg.title(title)
        dlg.resizable(False, False)

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text=prompt).pack(anchor="w", pady=(0, 6))

        init = initialvalue or ""
        var = tk.StringVar(master=dlg, value=init)
        ent = ttk.Entry(frm, textvariable=var, width=36)
        ent.pack(fill="x", pady=(0, 10))

        result: dict[str, str | None] = {"value": None}

        def ok() -> None:
            result["value"] = var.get()
            if dlg.winfo_exists():
                dlg.destroy()

        def cancel() -> None:
            if dlg.winfo_exists():
                dlg.destroy()

        btns = ttk.Frame(frm)
        btns.pack(fill="x")
        btn_group = ttk.Frame(btns)
        btn_group.pack(side="right")
        # Create OK before Cancel so Tab order is Entry -> OK -> Cancel
        btn_ok = ttk.Button(btn_group, text="OK", width=9, default="active", command=ok)
        btn_ok.pack(side="left", padx=(0, 6))
        btn_cancel = ttk.Button(btn_group, text="Cancel", width=9, command=cancel)
        btn_cancel.pack(side="left")

        def set_default(active_btn: ttk.Button) -> None:
            btn_ok.configure(default="active" if active_btn is btn_ok else "normal")
            btn_cancel.configure(default="active" if active_btn is btn_cancel else "normal")

        ent.bind("<FocusIn>", lambda _e: set_default(btn_ok))
        btn_ok.bind("<FocusIn>", lambda _e: set_default(btn_ok))
        btn_cancel.bind("<FocusIn>", lambda _e: set_default(btn_cancel))
        btn_ok.bind("<Right>", lambda _e: (btn_cancel.focus_set(), "break")[1])
        btn_cancel.bind("<Left>", lambda _e: (btn_ok.focus_set(), "break")[1])

        def on_return(_e=None) -> None:
            if dlg.focus_get() is btn_cancel:
                cancel()
            else:
                ok()

        dlg.protocol("WM_DELETE_WINDOW", cancel)
        dlg.bind("<Escape>", lambda _e: cancel())
        dlg.bind("<Return>", on_return)
        dlg.bind("<KP_Enter>", on_return)

        self._center_dialog(dlg, modal=True)
        ent.focus_set()
        if init:
            ent.selection_range(0, "end")
            ent.icursor("end")
        self.wait_window(dlg)
        return result["value"]

    def ask_choice(
        self,
        title: str,
        prompt: str,
        choices: list[str] | tuple[str, ...],
        *,
        initial_index: int = 0,
        ok_text: str = "OK",
    ) -> int | None:
        """Show a native modal ComboBox selection dialog (Win32 ComCtl32 v6 on Windows, ttk fallback elsewhere)."""
        if not choices:
            return None
        handled, idx = ask_choice_win32(
            self, title, prompt, choices, initial_index=initial_index, ok_text=ok_text
        )
        if handled:
            return idx
        return self._ask_choice_ttk(
            title, prompt, choices, initial_index=initial_index, ok_text=ok_text
        )

    def _ask_choice_ttk(
        self,
        title: str,
        prompt: str,
        choices: list[str] | tuple[str, ...],
        *,
        initial_index: int = 0,
        ok_text: str = "OK",
    ) -> int | None:
        """Fallback native ttk modal ComboBox selection dialog centered over the main window."""
        if not choices:
            return None
        safe_idx = initial_index if 0 <= initial_index < len(choices) else 0
        dlg = tk.Toplevel(self)
        dlg.withdraw()
        dlg.title(title)
        dlg.resizable(False, False)

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text=prompt).pack(anchor="w", pady=(0, 6))

        var = tk.StringVar(master=dlg, value=choices[safe_idx])
        cb = ttk.Combobox(frm, textvariable=var, values=list(choices), state="readonly", width=36)
        cb.pack(fill="x", pady=(0, 10))

        result: dict[str, int | None] = {"idx": None}

        def ok() -> None:
            idx = cb.current()
            if idx >= 0:
                result["idx"] = idx
            if dlg.winfo_exists():
                dlg.destroy()

        def cancel() -> None:
            if dlg.winfo_exists():
                dlg.destroy()

        btns = ttk.Frame(frm)
        btns.pack(fill="x")
        btn_group = ttk.Frame(btns)
        btn_group.pack(side="right")
        btn_ok = ttk.Button(btn_group, text=ok_text, width=9, default="active", command=ok)
        btn_ok.pack(side="left", padx=(0, 6))
        btn_cancel = ttk.Button(btn_group, text="Cancel", width=9, command=cancel)
        btn_cancel.pack(side="left")

        def set_default(active_btn: ttk.Button | None) -> None:
            btn_ok.configure(default="active" if active_btn is btn_ok else "normal")
            btn_cancel.configure(default="active" if active_btn is btn_cancel else "normal")

        cb.bind("<FocusIn>", lambda _e: set_default(None))
        btn_ok.bind("<FocusIn>", lambda _e: set_default(btn_ok))
        btn_cancel.bind("<FocusIn>", lambda _e: set_default(btn_cancel))
        btn_ok.bind("<Right>", lambda _e: (btn_cancel.focus_set(), "break")[1])
        btn_cancel.bind("<Left>", lambda _e: (btn_ok.focus_set(), "break")[1])

        def on_return(_e=None) -> None:
            if dlg.focus_get() is btn_cancel:
                cancel()
            else:
                ok()

        dlg.protocol("WM_DELETE_WINDOW", cancel)
        dlg.bind("<Escape>", lambda _e: cancel())
        dlg.bind("<Return>", on_return)
        dlg.bind("<KP_Enter>", on_return)

        self._center_dialog(dlg, modal=True)
        cb.focus_set()
        self.wait_window(dlg)
        return result["idx"]

    def _init_style(self) -> None:
        style = ttk.Style(self)
        active_theme = ""
        for theme in ("vista", "xpnative", "clam"):
            if theme in style.theme_names():
                try:
                    style.theme_use(theme)
                    active_theme = theme
                    break
                except tk.TclError:
                    pass
        if active_theme == "vista":
            # Replace Win95 dotted focus rect on TButton & TCombobox with crisp Windows 10 blue focus borders
            style.layout(
                "TButton",
                [
                    (
                        "Button.button",
                        {
                            "sticky": "nswe",
                            "children": [
                                (
                                    "Button.padding",
                                    {
                                        "sticky": "nswe",
                                        "children": [("Button.label", {"sticky": "nswe"})],
                                    },
                                )
                            ],
                        },
                    )
                ],
            )
            style.layout(
                "TCombobox",
                [
                    (
                        "Combobox.border",
                        {
                            "sticky": "nswe",
                            "children": [
                                ("Combobox.rightdownarrow", {"side": "right", "sticky": "ns"}),
                                (
                                    "Combobox.padding",
                                    {
                                        "sticky": "nswe",
                                        "children": [
                                            (
                                                "Combobox.background",
                                                {
                                                    "sticky": "nswe",
                                                    "children": [("Combobox.textarea", {"sticky": "nswe"})],
                                                },
                                            )
                                        ],
                                    },
                                ),
                            ],
                        },
                    )
                ],
            )
            style.map(
                "TCombobox",
                selectbackground=[("readonly", "SystemWindow"), ("!focus", "SystemWindow")],
                selectforeground=[("readonly", C_TEXT), ("!focus", C_TEXT)],
                foreground=[("disabled", "SystemGrayText"), ("readonly", "focus", C_TEXT)],
            )
            btn_pad, entry_pad, combo_pad = (6, 1), (4, 1), (4, 3)
        elif active_theme == "xpnative":
            btn_pad, entry_pad, combo_pad = (6, 0), (4, 2), (4, 1)
        else:
            btn_pad, entry_pad, combo_pad = (6, 1), (4, 1), (4, 1)
        style.configure("TLabel", font=FONT_UI, foreground=C_TEXT)
        style.configure("TButton", font=FONT_UI, padding=btn_pad)
        style.layout("Scan.TButton", [("Button.focus", {"children": [("Button.label", {})]})])
        style.configure("Scan.TButton", font=FONT_UI, padding=0, foreground=C_PRIMARY)
        style.map(
            "Scan.TButton",
            foreground=[("disabled", C_TEXT_MUTED), ("active", C_PRIMARY)],
            font=[("!disabled", "active", (*FONT_UI, "underline"))],
        )
        style.configure("TEntry", padding=entry_pad)
        style.configure("TCombobox", padding=combo_pad)
        style.configure("TCheckbutton", font=FONT_UI, foreground=C_TEXT)
        style.configure("TRadiobutton", font=FONT_UI, foreground=C_TEXT)
        style.configure("Treeview", rowheight=26, font=FONT_UI, foreground=C_TEXT)
        style.configure("Treeview.Heading", font=FONT_UI, foreground=C_TEXT_SECONDARY)

        # Native Windows 10 button focus: blue outline on FocusIn, Enter activates focused button
        def _btn_focus_in(e) -> None:
            if isinstance(e.widget, ttk.Button):
                e.widget.state(["alternate"])

        def _btn_focus_out(e) -> None:
            if isinstance(e.widget, ttk.Button) and str(e.widget.cget("default")) != "active":
                e.widget.state(["!alternate"])

        def _btn_invoke_enter(e) -> str | None:
            if isinstance(e.widget, ttk.Button) and not e.widget.instate(["disabled"]):
                e.widget.invoke()
                return "break"
            return None

        self.bind_class("TButton", "<FocusIn>", _btn_focus_in, add="+")
        self.bind_class("TButton", "<FocusOut>", _btn_focus_out, add="+")
        self.bind_class("TButton", "<Return>", _btn_invoke_enter)
        self.bind_class("TButton", "<KP_Enter>", _btn_invoke_enter)

        # Prevent mouse wheel / touchpad scroll over closed Comboboxes from changing values accidentally
        for seq in ("<MouseWheel>", "<Shift-MouseWheel>", "<Alt-MouseWheel>", "<TouchpadScroll>"):
            try:
                self.unbind_class("TCombobox", seq)
            except tk.TclError:
                pass

    def _build_menubar(self) -> None:
        # Windows omits the tearoff entry from the native menu bar. Keep the
        # Tk and Win32 positions aligned for MenuBarIcons._find.
        mb = tk.Menu(self, tearoff=False)

        # File
        m_file = Popup(mb, postcommand=self._sync_file_menu)
        self._m_file = m_file
        m_file.add_command(icon="open", label="Open Office File...", accelerator="Ctrl+O", command=self.on_open_file)
        self._recent_menu = Popup(m_file, postcommand=self._populate_recent_menu)
        m_file.add_cascade(icon="recent", label="Open Recent", menu=self._recent_menu)
        m_file.add_separator()
        m_file.add_command(icon="save", label="Save", accelerator="Ctrl+S", command=self.on_save)
        m_file.add_command(icon="saveAs", label="Save As...", accelerator="Ctrl+Shift+S", command=self.on_save_as)
        m_file.add_command(icon="office", label="Open in Office", command=self.on_open_in_office)
        m_file.add_separator()
        m_file.add_command(icon="down", label="Import XML File...", command=self.on_import_xml)
        m_file.add_command(icon="up", label="Export XML File...", command=self.on_export_xml)
        m_file.add_command(icon="copy", label="Copy XML to Clipboard", command=self.on_copy_xml)
        m_file.add_separator()
        m_file.add_command(icon="delete", label="Remove Custom UI from File...", command=self.on_remove_custom_ui)
        m_file.add_command(icon="delete", label="Close Document", accelerator="Ctrl+W", command=self.on_close_document)
        m_file.add_separator()
        m_file.add_command(icon="exit", label="Exit", command=self.on_close_request)
        mb.add_cascade(label="File", menu=m_file)

        # Edit
        m_edit = Popup(mb, postcommand=self._sync_edit_menu)
        self._m_edit = m_edit
        m_edit.add_command(icon="undo", label="Undo", accelerator="Ctrl+Z", command=self.on_undo)
        m_edit.add_command(icon="redo", label="Redo", accelerator="Ctrl+Y", command=self.on_redo)
        m_edit.add_separator()
        m_edit.add_command(icon="copy", label="Copy Node", accelerator="Ctrl+C", command=self.on_copy_node)
        m_edit.add_command(icon="paste", label="Paste Node", accelerator="Ctrl+V", command=self.on_paste_node)
        m_edit.add_command(icon="duplicate", label="Duplicate Node", accelerator="Ctrl+D", command=self.on_duplicate_node)
        m_edit.add_command(icon="rename", label="Rename", accelerator="F2", command=self.on_rename_node)
        m_edit.add_separator()
        m_edit.add_command(icon="up", label="Move Up", accelerator="Alt+Up", command=self.on_move_up)
        m_edit.add_command(icon="down", label="Move Down", accelerator="Alt+Down", command=self.on_move_down)
        m_edit.add_separator()
        m_edit.add_command(icon="delete", label="Delete", accelerator="Del", command=self.on_delete_node)
        mb.add_cascade(label="Edit", menu=m_edit)

        # Insert
        m_ins = Popup(mb)
        m_ins.add_command(icon="tab", label="New Custom Tab", command=self.on_add_tab)
        m_ins.add_command(icon="builtin", label="Add Built-in Tab (idMso)...", command=self.on_add_builtin_tab)
        m_ins.add_command(icon="group", label="New Group", command=self.on_add_group)
        m_ins.add_separator()
        for ctype in ("button", "toggleButton", "checkBox", "dropDown", "comboBox", "editBox", "menu", "splitButton", "separator"):
            m_ins.add_command(icon=ctype, label=node_title(ctype), command=lambda t=ctype: self.on_add_control(t))
        if _allowed_events_for_node is not None:
            m_ins.add_separator()
            self._m_ins_event = Popup(m_ins)
            m_ins.add_cascade(icon="event", label="Insert Event", menu=self._m_ins_event)
            m_ins.configure(postcommand=self._populate_insert_event_menubar)
        m_ins.add_separator()
        m_ins.add_command(
            icon="tab", label="Load Template: Basic & Medium",
            command=lambda: self.on_apply_template("basic_medium"),
        )
        m_ins.add_command(
            icon="group", label="Load Template: Advanced (All Controls)",
            command=lambda: self.on_apply_template("advanced_all"),
        )
        mb.add_cascade(label="Insert", menu=m_ins)

        # Tools
        m_tools = Popup(mb)
        m_tools.add_command(icon="xml", label="View XML...", accelerator="F6", command=self.on_view_xml)
        m_tools.add_command(icon="event", label="View / Copy VBA Stubs...", accelerator="F7", command=self.on_view_vba)
        if VbaEventPane is not None:
            m_tools.add_command(
                icon="scan", label="Scan VBA Macros (COM)",
                accelerator="Shift+F7",
                command=self.on_scan_vba_com,
            )
        m_tools.add_command(icon="checkBox", label="Validate Ribbon", accelerator="F8", command=self.on_validate)
        m_tools.add_separator()
        m_tools.add_command(icon="images", label="Manage Custom PNG Icons...", command=self.on_manage_icons)
        if VbaEventPane is not None:
            m_tools.add_command(icon="settings", label="VBA Settings...", command=self._show_vba_settings)
        mb.add_cascade(label="Tools", menu=m_tools)

        self.configure(menu=mb)

    def _open_recent_file(self, path: str) -> None:
        if not self._confirm_discard_changes():
            return
        self.load_office_file(path)

    def _populate_recent_menu(self) -> None:
        self._recent_menu.delete(0, "end")
        recents = get_recent_files(existing_only=True)
        if not recents:
            self._recent_menu.add_command(label="(No recent files)", state="disabled")
            return
        name_counts: dict[str, int] = {}
        for path in recents:
            bn = os.path.basename(path).lower()
            name_counts[bn] = name_counts.get(bn, 0) + 1
        for path in recents:
            bn = os.path.basename(path)
            label = f"{bn}  ({os.path.dirname(path)})" if name_counts[bn.lower()] > 1 else bn
            self._recent_menu.add_command(
                icon="office", label=label,
                command=lambda p=path: self._open_recent_file(p),
            )
        self._recent_menu.add_separator()
        self._recent_menu.add_command(icon="delete", label="Clear Recent Files", command=clear_recent_files)
        if getattr(self, "_menu_icons", None):
            self._menu_icons.refresh(self._recent_menu)

    def _build_ui(self) -> None:
        # 1. Slim Toolbar
        tb = ttk.Frame(self, padding=(8, 5))
        tb.pack(side="top", fill="x")

        ttk.Button(tb, text="Open", width=7, command=self.on_open_file).pack(side="left", padx=(0, 3))
        self.btn_save = ttk.Button(tb, text="Save", width=7, command=self.on_save)
        self.btn_save.pack(side="left", padx=(0, 6))
        ttk.Separator(tb, orient="vertical").pack(side="left", fill="y", padx=4, pady=2)

        self.btn_undo = ttk.Button(tb, text="Undo", width=6, command=self.on_undo)
        self.btn_undo.pack(side="left", padx=(0, 3))
        self.btn_redo = ttk.Button(tb, text="Redo", width=6, command=self.on_redo)
        self.btn_redo.pack(side="left", padx=(0, 6))
        ttk.Separator(tb, orient="vertical").pack(side="left", fill="y", padx=4, pady=2)

        ttk.Button(tb, text="XML", width=6, command=self.on_view_xml).pack(side="left", padx=(0, 3))
        ttk.Button(tb, text="VBA", width=6, command=self.on_view_vba).pack(side="left", padx=(0, 3))
        ttk.Button(tb, text="Validate", width=8, command=self.on_validate).pack(side="left")

        self.lbl_doc_badge = ttk.Label(tb, text="Untitled", font=FONT_UI_SMALL, foreground=C_TEXT_MUTED)
        self.lbl_doc_badge.pack(side="right", padx=(6, 2))

        ttk.Separator(self, orient="horizontal").pack(side="top", fill="x")

        # 2. Operation feedback stays visible directly below the toolbar.
        sb = ttk.Frame(self, padding=(10, 3))
        sb.pack(side="top", fill="x")

        self.lbl_status = ttk.Label(sb, text="Ready", font=FONT_UI_SMALL, foreground=C_TEXT_SECONDARY)
        self.lbl_status.pack(side="left")
        sb.bind("<Configure>", lambda e: self.lbl_status.configure(wraplength=max(100, e.width - 24)))

        # 3. Main 2-column PanedWindow (Tree | Properties or VBA Event Pane)
        self.paned = ttk.PanedWindow(self, orient="horizontal")
        self.paned.pack(side="top", fill="both", expand=True)

        self.tree_pane = TreePane(
            self.paned,
            self,
            on_select=self._on_tree_select,
            on_select_event=self._on_tree_select_event,
        )
        self.lbl_counts = self.tree_pane.lbl_counts
        self._right_host = ttk.Frame(self.paned)
        self.prop_pane = PropPane(self._right_host, self)
        self.prop_pane.pack(fill="both", expand=True)
        self.vba_event_pane = (
            VbaEventPane(self._right_host, self) if VbaEventPane is not None else None
        )

        self.paned.add(self.tree_pane, weight=45)
        self.paned.add(self._right_host, weight=55)
        self.paned.bind("<Configure>", self._on_paned_configure)
        self.paned.bind("<B1-Motion>", self._clamp_sash, add="+")
        self.paned.bind("<ButtonRelease-1>", self._clamp_sash, add="+")

    def _pane_min_widths(self) -> tuple[int, int]:
        """Return DPI-aware `(min_tree_w, min_prop_w)` so neither pane clips its controls."""
        min_left = max(380, self.tree_pane.min_required_width())
        event_row_width = (
            max(self.vba_event_pane.btn_scan.master.winfo_reqwidth(),
                self.vba_event_pane._callback_controls.winfo_reqwidth()) + 16
            if self.vba_event_pane is not None else 0
        )
        min_right = max(360, int(round(360 * min_left / 380)), event_row_width)
        return min_left, min_right

    def _clamp_sash(self, _event=None) -> None:
        pw = self.paned.winfo_width()
        if pw <= 1:
            return
        min_left, min_right = self._pane_min_widths()
        max_left = pw - min_right
        if max_left < min_left:
            return
        try:
            cur = self.paned.sashpos(0)
            clamped = max(min_left, min(cur, max_left))
            if clamped != cur:
                self.paned.sashpos(0, clamped)
        except tk.TclError:
            pass

    def _on_paned_configure(self, event) -> None:
        if event.width < 300:
            return
        min_left, min_right = self._pane_min_widths()
        max_left = event.width - min_right
        if max_left < min_left:
            return
        if self._pending_sash_ratio is not None:
            ratio = self._pending_sash_ratio
            self._pending_sash_ratio = None
            pos = max(min_left, min(int(round(event.width * ratio)), max_left))
            try:
                self.paned.sashpos(0, pos)
            except tk.TclError:
                pass
            return
        self._clamp_sash()

    def _focus_in_input(self) -> bool:
        try:
            w = self.focus_get()
        except (tk.TclError, KeyError):
            return False
        return isinstance(w, (tk.Entry, tk.Text, tk.Listbox, ttk.Entry, ttk.Combobox))

    def _handle_ctrl_s(self, event) -> str:
        # Check physical Shift modifier bit (0x0001) so CapsLock never hijacks Ctrl+S into Save As.
        if event.state & 0x0001:
            self.on_save_as()
        else:
            self.on_save()
        return "break"

    def _bind_shortcuts(self) -> None:
        self.bind("<Control-s>", self._handle_ctrl_s)
        self.bind("<Control-S>", self._handle_ctrl_s)
        self.bind("<Control-Shift-s>", lambda _e: (self.on_save_as(), "break")[1])
        self.bind("<Control-Shift-S>", lambda _e: (self.on_save_as(), "break")[1])

        for seq, fn in (
            ("<Control-o>", self.on_open_file),
            ("<Control-O>", self.on_open_file),
            ("<Control-f>", self.tree_pane.focus_filter),
            ("<Control-F>", self.tree_pane.focus_filter),
            ("<Control-w>", self.on_close_document),
            ("<Control-W>", self.on_close_document),
            ("<F6>", self.on_view_xml),
            ("<F7>", self.on_view_vba),
            ("<F8>", self.on_validate),
        ):
            self.bind(seq, lambda _e, f=fn: (f(), "break")[1])
        if VbaEventPane is not None:
            self.bind("<Shift-F7>", lambda _e: (self.on_scan_vba_com(), "break")[1])

        for seq, fn in (
            ("<Control-z>", self.on_undo),
            ("<Control-Z>", self.on_undo),
            ("<Control-y>", self.on_redo),
            ("<Control-Y>", self.on_redo),
            ("<Control-c>", self.on_copy_node),
            ("<Control-C>", self.on_copy_node),
            ("<Control-v>", self.on_paste_node),
            ("<Control-V>", self.on_paste_node),
            ("<Control-d>", self.on_duplicate_node),
            ("<Control-D>", self.on_duplicate_node),
            ("<F2>", self.on_rename_node),
            ("<Delete>", self.on_delete_node),
            ("<Alt-Up>", self.on_move_up),
            ("<Alt-Down>", self.on_move_down),
        ):
            self.bind(seq, lambda _e, f=fn: None if self._focus_in_input() else (f(), "break")[1])

    # ------------------------------------------------------------------ state & refresh
    @staticmethod
    def _freeze_value(val):
        if isinstance(val, dict):
            return tuple((k, EasyRibbonDesigner._freeze_value(v)) for k, v in sorted(val.items()))
        if isinstance(val, list):
            return tuple(EasyRibbonDesigner._freeze_value(v) for v in val)
        return val

    @classmethod
    def _node_signature(cls, node: RibbonNode) -> tuple:
        return (
            node.node_type,
            node.node_id,
            node.label,
            cls._freeze_value(node.attributes),
            cls._freeze_value(node.preserved_blocks) if node.node_type == "root" else (),
            tuple(cls._node_signature(ch) for ch in node.children),
        )

    def _design_signature(self) -> tuple:
        model_sig = self._node_signature(self.ribbon_model) if self._has_content() else None
        cache = self._icon_hash_cache
        icons_sig_list: list[tuple[str, bytes]] = []
        for k, v in sorted(self.custom_icons.items()):
            cached = cache.get(k)
            if cached is not None and cached[0] is v:
                digest = cached[1]
            else:
                digest = hashlib.blake2b(v, digest_size=16).digest()
                cache[k] = (v, digest)
            icons_sig_list.append((k, digest))
        if len(cache) > len(self.custom_icons):
            for stale in set(cache.keys()) - self.custom_icons.keys():
                cache.pop(stale, None)
        return (model_sig, self.xml_namespace, tuple(icons_sig_list))

    def _has_content(self) -> bool:
        pb = self.ribbon_model.preserved_blocks
        return bool(
            self.ribbon_model.children
            or self.ribbon_model.active_preserved_tags()
            or self.ribbon_model.attributes
            or pb.get("customui_attribs")
            or pb.get("ribbon_attribs")
            or pb.get("documentation")
            or pb.get("customui_leading_comments")
            or pb.get("customui_trailing_comments")
            or pb.get("ribbon_leading_comments")
            or pb.get("ribbon_trailing_comments")
        )

    def is_dirty(self) -> bool:
        return self._design_signature() != self._saved_signature

    def _mark_saved(self) -> None:
        self._saved_signature = self._design_signature()

    def set_status(self, message: str, *, error: bool = False, ok: bool = False) -> None:
        fg = C_DANGER if error else (C_SUCCESS if ok else C_TEXT_SECONDARY)
        self.lbl_status.configure(text=message, foreground=fg)

    def _show_right_pane(self, mode: str) -> None:
        if mode == "event" and self.vba_event_pane is not None:
            self.prop_pane.pack_forget()
            if self.vba_event_pane.winfo_manager() != "pack":
                self.vba_event_pane.pack(fill="both", expand=True)
        else:
            if self.vba_event_pane is not None:
                self.vba_event_pane.pack_forget()
                self.vba_event_pane.clear_selection()
            if self.prop_pane.winfo_manager() != "pack":
                self.prop_pane.pack(fill="both", expand=True)

    def _populate_insert_event_menubar(self) -> None:
        if not hasattr(self, "_m_ins_event") or _allowed_events_for_node is None:
            return
        self._m_ins_event.delete(0, "end")
        node = self.selected_node
        if node is None:
            self._m_ins_event.add_command(label="(No control selected)", state="disabled")
            return
        if not self.tree_pane._populate_insert_event_menu(self._m_ins_event, node):
            self._m_ins_event.add_command(label="(No events available)", state="disabled")

    def allowed_node_events(self, node: RibbonNode | None) -> tuple[str, ...]:
        if _allowed_events_for_node is None or node is None:
            return ()
        return _allowed_events_for_node(node)

    def get_node_event_macro(self, node: RibbonNode, attr_name: str) -> str:
        if _node_attr_macro is None:
            return ""
        return _node_attr_macro(node, attr_name)

    def list_node_events(
        self, node: RibbonNode, pinned_attrs: list[str] | tuple[str, ...] = ()
    ) -> list[tuple[str, str]]:
        if _list_node_events is None:
            return []
        return _list_node_events(node, pinned_attrs)

    def available_node_events(self, node: RibbonNode) -> tuple[str, ...]:
        if _allowed_events_for_node is None or self.vba_event_pane is None:
            return ()
        return _allowed_events_for_node(node)

    def visible_node_events(self, node: RibbonNode) -> list[tuple[str, str]]:
        pinned = self.tree_pane._pinned_events.get(id(node), ())
        return self.list_node_events(node, pinned)

    def open_event_editor(self, node: RibbonNode, attr_name: str) -> None:
        if attr_name in self.available_node_events(node):
            self.tree_pane.insert_event_for_node(node, attr_name)

    def format_event_row(self, node: RibbonNode, attr_name: str, macro_name: str) -> str:
        if _event_tree_display is None:
            return attr_name
        snap = self.vba_event_pane.snapshot if self.vba_event_pane is not None else None
        by_key = self.vba_event_pane.items_by_key if self.vba_event_pane is not None else None
        return _event_tree_display(node, attr_name, macro_name, snap, by_key)

    def event_row_tag(self, node: RibbonNode, attr_name: str, macro_name: str) -> str:
        if _event_tree_tag is None:
            return "event_muted"
        snap = self.vba_event_pane.snapshot if self.vba_event_pane is not None else None
        by_key = self.vba_event_pane.items_by_key if self.vba_event_pane is not None else None
        return _event_tree_tag(node, attr_name, macro_name, snap, by_key)

    def refresh_tree_events(self) -> None:
        self.tree_pane.refresh_event_rows()

    def select_control_node(self, node: RibbonNode) -> None:
        self.selected_event = None
        self.tree_pane.refresh(select_node=node)
        self._on_tree_select(node)

    def _refresh_all(
        self,
        select_node: RibbonNode | None = None,
        *,
        select_event: tuple[RibbonNode, str] | None = None,
    ) -> None:
        if select_node is not None:
            self.selected_node = select_node
        if self.selected_node is None:
            self.selected_node = self.ribbon_model
        self.selected_event = select_event

        if select_event is not None:
            self.tree_pane.pin_event(*select_event)
        if self.vba_event_pane is not None:
            self.vba_event_pane.recompute_analysis()
        self.tree_pane.refresh(select_node=self.selected_node, select_event=self.selected_event)
        if self.selected_event is not None and self.vba_event_pane is not None:
            self._show_right_pane("event")
            self.vba_event_pane.show_event(*self.selected_event)
        else:
            self._show_right_pane("prop")
            self.prop_pane.refresh(self.selected_node)
        self._update_chrome()

    def _refresh_node_in_place(self, node: RibbonNode, *, refresh_inspector: bool = False) -> None:
        if self.vba_event_pane is not None:
            self.vba_event_pane.recompute_analysis()
        self.tree_pane.update_node(node)
        if self.selected_event is not None and self.vba_event_pane is not None:
            self.vba_event_pane.show_event(*self.selected_event)
        elif refresh_inspector and self.selected_node is node:
            self.prop_pane.refresh(node)
        elif self.selected_node is node:
            self.prop_pane.update_header(node)
        self._update_chrome()

    def _update_chrome(self) -> None:
        dirty = self.is_dirty()
        fname = os.path.basename(self.file_path) if self.file_path else "Untitled"
        star = " *" if dirty else ""
        self.title(f"{fname}{star} — {__app_name__} v{__version__}")
        self.lbl_doc_badge.configure(
            text=f"{fname}  ({self.xml_part_label}){star}",
            foreground=C_PRIMARY if dirty else C_TEXT_MUTED,
        )

        tabs = len(self.ribbon_model.children)
        groups = sum(len(t.children) for t in self.ribbon_model.children)
        controls = self._count_controls(self.ribbon_model)
        self.lbl_counts.configure(text=f"{tabs} Tab · {groups} Group · {controls} Control")
        self._update_action_states()
        if self._viewers:
            self._sync_open_viewers()

    @staticmethod
    def _set_btn_enabled(btn: ttk.Button, enabled: bool) -> None:
        if enabled:
            btn.state(["!disabled"])
        else:
            btn.state(["disabled", "!alternate"])

    @staticmethod
    def _can_move_node(node: RibbonNode | None) -> tuple[bool, bool]:
        if node is None or node.parent is None:
            return False, False
        parent = node.parent
        if parent.node_type == "splitButton" or node.node_type == "dialogBoxLauncher":
            return False, False
        siblings = parent.children
        try:
            idx = siblings.index(node)
        except ValueError:
            return False, False
        max_idx = len(siblings) - 1
        if parent.node_type == "group":
            launcher_idx = next(
                (i for i, ch in enumerate(siblings) if ch.node_type == "dialogBoxLauncher"),
                None,
            )
            if launcher_idx is not None:
                max_idx = launcher_idx - 1
        return idx > 0, idx < max_idx

    @staticmethod
    def _can_rename_node(node: RibbonNode | None) -> bool:
        if not node or node.node_type in (
            "root",
            "separator",
            "menuSeparator",
            "dialogBoxLauncher",
            "splitButton",
            "box",
            "buttonGroup",
        ):
            return False
        if node.node_type == "menu" and node.parent and node.parent.node_type == "splitButton":
            return False
        return "idMso" not in node.attributes

    @staticmethod
    def _can_duplicate_node(node: RibbonNode | None) -> bool:
        if not node or node.parent is None:
            return False
        if node.node_type == "dialogBoxLauncher" or node.parent.node_type == "splitButton":
            return False
        if node.node_type == "tab" and "idMso" in node.attributes:
            return False
        return True

    @staticmethod
    def _can_add_item(node: RibbonNode | None) -> bool:
        if node is None:
            return False
        if node.node_type in ("dropDown", "comboBox", "gallery"):
            return True
        return bool(node.parent and node.parent.node_type in ("dropDown", "comboBox", "gallery"))

    def _update_action_states(self) -> None:
        """Synchronize enabled/disabled state of context-sensitive toolbar and tree buttons."""
        self._set_btn_enabled(self.btn_save, bool(self.file_path))
        self._set_btn_enabled(self.btn_undo, bool(self._undo_stack))
        self._set_btn_enabled(self.btn_redo, bool(self._redo_stack))

        if self.selected_event is not None:
            self.tree_pane.set_action_states(
                can_expand=bool(self.ribbon_model.children),
                can_up=False,
                can_down=False,
                can_delete=True,
            )
            return

        node = self.selected_node
        can_up, can_down = self._can_move_node(node)
        can_delete = bool(node is not None and node.node_type != "root" and node.parent is not None)
        self.tree_pane.set_action_states(
            can_expand=bool(self.ribbon_model.children),
            can_up=can_up,
            can_down=can_down,
            can_delete=can_delete,
        )

    def _sync_file_menu(self) -> None:
        doc_state = "normal" if self.file_path else "disabled"
        for label in ("Save", "Save As...", "Open in Office", "Remove Custom UI from File...", "Close Document"):
            self._m_file.entryconfigure(label, state=doc_state)

    def _sync_edit_menu(self) -> None:
        if self.selected_event is not None:
            states = (
                ("Undo", bool(self._undo_stack)),
                ("Redo", bool(self._redo_stack)),
                ("Copy Node", False),
                ("Paste Node", False),
                ("Duplicate Node", False),
                ("Rename", False),
                ("Move Up", False),
                ("Move Down", False),
                ("Delete", True),
            )
            for label, enabled in states:
                self._m_edit.entryconfigure(label, state="normal" if enabled else "disabled")
            return

        node = self.selected_node
        can_up, can_down = self._can_move_node(node)
        can_delete = bool(node is not None and node.node_type != "root" and node.parent is not None)
        states = (
            ("Undo", bool(self._undo_stack)),
            ("Redo", bool(self._redo_stack)),
            ("Copy Node", bool(node is not None and node.node_type != "root")),
            ("Paste Node", self.has_clipboard()),
            ("Duplicate Node", self._can_duplicate_node(node)),
            ("Rename", self._can_rename_node(node)),
            ("Move Up", can_up),
            ("Move Down", can_down),
            ("Delete", can_delete),
        )
        for label, enabled in states:
            self._m_edit.entryconfigure(label, state="normal" if enabled else "disabled")

    def _sync_open_viewers(self) -> None:
        for key, (dlg, txt) in list(self._viewers.items()):
            if not dlg.winfo_exists():
                self._viewers.pop(key, None)
                continue
            if key == "xml":
                title = f"Ribbon XML ({self.xml_part_label})"
                content = model_to_xml(self.ribbon_model, namespace=self.xml_namespace)
            elif key == "vba":
                title = "VBA Callback Stubs"
                content = generate_vba_code(self.ribbon_model)
            else:
                continue
            if dlg.title() != title:
                dlg.title(title)
            if txt.get("1.0", "end-1c") != content:
                yview = txt.yview()
                txt.configure(state="normal")
                txt.delete("1.0", "end")
                txt.insert("1.0", content)
                txt.configure(state="disabled")
                if yview:
                    txt.yview_moveto(yview[0])

    def _count_controls(self, node: RibbonNode) -> int:
        total = 0
        for ch in node.children:
            if ch.node_type not in ("tab", "group", "item"):
                total += 1
            total += self._count_controls(ch)
        return total

    def _on_tree_select(self, node: RibbonNode | None) -> None:
        target = node or self.ribbon_model
        if self.selected_event is None and target is self.selected_node and self.prop_pane._node is target:
            self._show_right_pane("prop")
            self._update_action_states()
            return
        self.prop_pane.flush()
        self.selected_node = target
        self.selected_event = None
        self._show_right_pane("prop")
        self.prop_pane.refresh(self.selected_node)
        self._update_action_states()

    def _on_tree_select_event(self, node: RibbonNode, attr_name: str) -> None:
        self.prop_pane.flush()
        self.selected_node = node
        self.selected_event = (node, attr_name)
        if self.vba_event_pane is not None:
            self._show_right_pane("event")
            self.vba_event_pane.show_event(node, attr_name)
        else:
            self._show_right_pane("prop")
            self.prop_pane.refresh(node)
        self._update_action_states()

    # ------------------------------------------------------------------ undo / redo
    def _selection_index_path(self, node: RibbonNode | None) -> tuple[int, ...]:
        if node is None or node is self.ribbon_model:
            return ()
        path: list[int] = []
        cur = node
        while cur is not None and cur.parent is not None:
            try:
                path.append(cur.parent.children.index(cur))
            except ValueError:
                return ()
            cur = cur.parent
        path.reverse()
        return tuple(path)

    def _resolve_index_path(self, path: tuple[int, ...]) -> RibbonNode:
        cur = self.ribbon_model
        for idx in path:
            if 0 <= idx < len(cur.children):
                cur = cur.children[idx]
            else:
                break
        return cur

    def _push_undo(self) -> None:
        self._undo_stack.append(
            (self.ribbon_model.clone(), self.xml_namespace, dict(self.custom_icons))
        )
        if len(self._undo_stack) > 40:
            self._undo_stack.pop(0)
        self._redo_stack.clear()

    def on_undo(self) -> None:
        self.prop_pane.flush()
        if not self._undo_stack:
            return
        sel_path = self._selection_index_path(self.selected_node)
        ev_attr = self.selected_event[1] if self.selected_event is not None else None
        self._redo_stack.append(
            (self.ribbon_model.clone(), self.xml_namespace, dict(self.custom_icons))
        )
        self.ribbon_model, self.xml_namespace, self.custom_icons = self._undo_stack.pop()
        self.tree_pane.clear_pinned_events()
        restored = self._resolve_index_path(sel_path)
        ev_sel = (
            (restored, ev_attr)
            if (ev_attr and ev_attr in self.allowed_node_events(restored))
            else None
        )
        self._refresh_all(restored, select_event=ev_sel)
        self.set_status("Undone")

    def on_redo(self) -> None:
        self.prop_pane.flush()
        if not self._redo_stack:
            return
        sel_path = self._selection_index_path(self.selected_node)
        ev_attr = self.selected_event[1] if self.selected_event is not None else None
        self._undo_stack.append(
            (self.ribbon_model.clone(), self.xml_namespace, dict(self.custom_icons))
        )
        self.ribbon_model, self.xml_namespace, self.custom_icons = self._redo_stack.pop()
        self.tree_pane.clear_pinned_events()
        restored = self._resolve_index_path(sel_path)
        ev_sel = (
            (restored, ev_attr)
            if (ev_attr and ev_attr in self.allowed_node_events(restored))
            else None
        )
        self._refresh_all(restored, select_event=ev_sel)
        self.set_status("Redone")

    # ------------------------------------------------------------------ ID & property mutations
    def collect_all_ids(self, exclude: RibbonNode | None = None) -> set[str]:
        ids: set[str] = set()

        def walk(n: RibbonNode) -> None:
            if (
                n is not exclude
                and n.node_type not in ("root", "dialogBoxLauncher")
                and "idMso" not in n.attributes
                and "idQ" not in n.attributes
            ):
                ids.add(n.node_id)
            for ch in n.children:
                walk(ch)

        walk(self.ribbon_model)
        return ids

    def _next_unique_id(self, node_type: str, label: str = "") -> str:
        used = self.collect_all_ids()
        derived = derive_node_id(node_type, label, used)
        if derived:
            return derived
        prefix = ID_PREFIXES.get(node_type, f"{node_type}_")
        idx = 1
        while f"{prefix}{idx}" in used:
            idx += 1
        return f"{prefix}{idx}"

    def set_xml_namespace(self, ns: str) -> None:
        if ns == self.xml_namespace:
            return
        self._push_undo()
        self.xml_namespace = ns
        self._refresh_node_in_place(self.ribbon_model)
        self.set_status(f"Switched schema to {self.xml_part_label}")

    def apply_onload_callback(self, value: str, *, refresh_inspector: bool = False) -> None:
        old = (
            self.ribbon_model.attributes.get("onLoad")
            or self.ribbon_model.preserved_blocks.get("customui_attribs", {}).get("onLoad")
            or ""
        )
        if value == old:
            return
        self._push_undo()
        if value:
            self.ribbon_model.attributes["onLoad"] = value
            self.ribbon_model.preserved_blocks["customui_attribs"]["onLoad"] = value
        else:
            self.ribbon_model.attributes.pop("onLoad", None)
            self.ribbon_model.preserved_blocks["customui_attribs"].pop("onLoad", None)
        self._refresh_node_in_place(self.ribbon_model, refresh_inspector=refresh_inspector)

    def apply_start_from_scratch(self, enabled: bool) -> None:
        ra = self.ribbon_model.preserved_blocks["ribbon_attribs"]
        old = ra.get("startFromScratch") == "true"
        if enabled == old:
            return
        self._push_undo()
        if enabled:
            ra["startFromScratch"] = "true"
        else:
            ra.pop("startFromScratch", None)
        self._refresh_node_in_place(self.ribbon_model)

    def apply_node_label(
        self, node: RibbonNode, label: str, *, refresh_inspector: bool = False
    ) -> None:
        if label == node.label:
            return
        self._push_undo()
        node.label = label
        self._refresh_node_in_place(node, refresh_inspector=refresh_inspector)

    def apply_node_id(
        self, node: RibbonNode, new_id: str, *, refresh_inspector: bool = False
    ) -> None:
        if not new_id:
            if self.selected_node is node:
                self.prop_pane.refresh(node)
            return
        if new_id == node.node_id:
            return
        if not RE_NODE_ID.match(new_id):
            messagebox.showwarning(
                "Invalid ID",
                "Control ID must start with a letter or '_' and contain only letters, digits, and '_'.",
                parent=self,
            )
            self.prop_pane.refresh(node)
            return
        if new_id in self.collect_all_ids(exclude=node):
            messagebox.showwarning("Duplicate ID", f"ID '{new_id}' is already used.", parent=self)
            self.prop_pane.refresh(node)
            return
        self._push_undo()
        node.node_id = new_id
        self._refresh_node_in_place(node, refresh_inspector=refresh_inspector)

    def apply_node_attr(
        self, node: RibbonNode, key: str, value: str, *, refresh_inspector: bool = False
    ) -> None:
        old = node.attributes.get(key, "")
        if value == old:
            return
        self._push_undo()
        if value:
            node.attributes[key] = value
        else:
            node.attributes.pop(key, None)
        self._refresh_node_in_place(node, refresh_inspector=refresh_inspector)

    def apply_callback_binding(
        self,
        node: RibbonNode,
        attr_name: str,
        value: str,
        *,
        refresh_inspector: bool = True,
        keep_event_selection: bool = False,
    ) -> None:
        """Apply or clear any RibbonX callback (`onLoad`, `onAction`, `onChange`, `get*`) with Undo/Redo."""
        if keep_event_selection:
            self.selected_event = (node, attr_name)
        if attr_name == "onLoad" or node.node_type == "root":
            self.apply_onload_callback(value, refresh_inspector=refresh_inspector)
        else:
            self.apply_node_attr(node, attr_name, value, refresh_inspector=refresh_inspector)

    def apply_node_position(self, node: RibbonNode, key: str | None, value: str) -> None:
        """Set one relative position or restore the default, as a single undo step."""
        if key not in (None, "insertAfterMso", "insertBeforeMso"):
            raise ValueError(f"Unsupported position key: {key}")
        value = value.strip() if key is not None else ""
        old_after = node.attributes.get("insertAfterMso", "")
        old_before = node.attributes.get("insertBeforeMso", "")
        new_after = value if key == "insertAfterMso" else ""
        new_before = value if key == "insertBeforeMso" else ""
        if (old_after, old_before) == (new_after, new_before):
            return
        self._push_undo()
        node.attributes.pop("insertAfterMso", None)
        node.attributes.pop("insertBeforeMso", None)
        if new_after:
            node.attributes["insertAfterMso"] = new_after
        if new_before:
            node.attributes["insertBeforeMso"] = new_before
        self._refresh_node_in_place(node)

    def apply_node_icon_mso(self, node: RibbonNode, icon_mso: str) -> None:
        old = node.attributes.get("imageMso", "")
        had_image = "image" in node.attributes
        if icon_mso == old and (not icon_mso or not had_image):
            return
        self._push_undo()
        if icon_mso:
            node.attributes["imageMso"] = icon_mso
            node.attributes.pop("image", None)
        else:
            node.attributes.pop("imageMso", None)
        self._refresh_node_in_place(node, refresh_inspector=bool(icon_mso and had_image))

    def attach_custom_png(self, node: RibbonNode, icon_id: str, png_bytes: bytes) -> None:
        self._push_undo()
        self.custom_icons[icon_id] = png_bytes
        node.attributes["image"] = icon_id
        node.attributes.pop("imageMso", None)
        self._refresh_node_in_place(node, refresh_inspector=True)
        self.set_status(f"Attached custom PNG '{icon_id}'")

    def clear_node_icon(self, node: RibbonNode) -> None:
        if "image" not in node.attributes and "imageMso" not in node.attributes:
            return
        self._push_undo()
        node.attributes.pop("image", None)
        node.attributes.pop("imageMso", None)
        self._refresh_node_in_place(node, refresh_inspector=True)

    # ------------------------------------------------------------------ structural CRUD
    def _ancestor_of_type(self, node: RibbonNode | None, target_type: str) -> RibbonNode | None:
        cur = node
        while cur is not None:
            if cur.node_type == target_type:
                return cur
            cur = cur.parent
        return None

    def _ensure_tab(self) -> RibbonNode:
        tab = self._ancestor_of_type(self.selected_node, "tab")
        if tab is not None:
            return tab
        if self.ribbon_model.children:
            return self.ribbon_model.children[-1]
        tab = RibbonNode("tab", self._next_unique_id("tab", "Custom"), "Custom")
        self.ribbon_model.add_child(tab)
        return tab

    def _ensure_group(self) -> RibbonNode:
        grp = self._ancestor_of_type(self.selected_node, "group")
        if grp is not None:
            return grp
        tab = self._ensure_tab()
        if tab.children:
            return tab.children[-1]
        grp = RibbonNode("group", self._next_unique_id("group", "Main"), "Main")
        tab.add_child(grp)
        return grp

    def on_add_tab(self) -> None:
        self.prop_pane.flush()
        label = self.ask_text("Add Tab", "Tab label:", initialvalue="My Tools")
        if not label or not label.strip():
            return
        self._push_undo()
        tab = RibbonNode("tab", self._next_unique_id("tab", label.strip()), label.strip())
        self.ribbon_model.add_child(tab)
        self._refresh_all(tab)
        self.set_status(f"Added Tab '{tab.label}'")

    def on_add_builtin_tab(self) -> None:
        self.prop_pane.flush()
        choices = (
            [(t[0], t[1]) for t in EXCEL_BUILTIN_RIBBON]
            if self.detected_host in (None, "excel")
            else list(COMMON_BUILTIN_TABS)
        )
        labels = [f"{lbl} ({mso})" for mso, lbl in choices]
        idx = self.ask_choice(
            "Add Built-in Tab",
            "Select an Office built-in tab (idMso):",
            labels,
            ok_text="Add",
        )
        if idx is None or not (0 <= idx < len(choices)):
            return
        mso_id, lbl = choices[idx]
        if any(t.attributes.get("idMso") == mso_id for t in self.ribbon_model.children):
            messagebox.showinfo(
                "Already Exists",
                f"Built-in Tab '{mso_id}' is already in the Ribbon.",
                parent=self,
            )
            return
        self._push_undo()
        tab = RibbonNode("tab", mso_id, lbl)
        tab.attributes["idMso"] = mso_id
        self.ribbon_model.add_child(tab)
        self._refresh_all(tab)
        self.set_status(f"Added built-in Tab '{mso_id}'")

    @staticmethod
    def _can_contain(parent_type: str, child_type: str) -> bool:
        allowed = _CONTAINER_ALLOWED_CHILDREN.get(parent_type)
        return allowed is not None and child_type in allowed

    @staticmethod
    def _insert_control_into_parent(parent: RibbonNode, node: RibbonNode, index: int | None = None) -> None:
        """Insert a control while keeping `<dialogBoxLauncher>` strictly as the last child of `<group>`."""
        if parent.node_type == "group" and node.node_type != "dialogBoxLauncher":
            launcher_idx = next(
                (i for i, ch in enumerate(parent.children) if ch.node_type == "dialogBoxLauncher"),
                None,
            )
            if launcher_idx is not None:
                if index is None or index > launcher_idx:
                    index = launcher_idx
        parent.add_child(node, index=index)

    def on_add_group(self) -> None:
        self.prop_pane.flush()
        label = self.ask_text("Add Group", "Group label:", initialvalue="Actions")
        if not label or not label.strip():
            return
        self._push_undo()
        tab = self._ensure_tab()
        grp = RibbonNode("group", self._next_unique_id("group", label.strip()), label.strip())
        tab.add_child(grp)
        self._refresh_all(grp)
        self.set_status(f"Added Group '{grp.label}'")

    def on_add_button(self) -> None:
        self.on_add_control("button")

    def on_add_control(self, control_type: str) -> None:
        self.prop_pane.flush()

        # Choose sensible parent based on control_type and current selection
        sel = self.selected_node
        if control_type == "item":
            parent = sel if (sel and sel.node_type in ("dropDown", "comboBox", "gallery")) else None
            if parent is None and sel and sel.parent and sel.parent.node_type in ("dropDown", "comboBox", "gallery"):
                parent = sel.parent
            if parent is None:
                messagebox.showinfo("Select DropDown", "Select a DropDown, ComboBox, or Gallery first.", parent=self)
                return
        elif sel and sel.node_type in ("menu", "box", "buttonGroup"):
            parent = sel
        elif sel and sel.node_type == "splitButton":
            parent = next((ch for ch in sel.children if ch.node_type == "menu"), None)
            if parent is None:
                messagebox.showinfo(
                    "Invalid Container",
                    "<splitButton> requires a child <menu> before adding menu items.",
                    parent=self,
                )
                return
        else:
            parent = None

        parent_type = parent.node_type if parent is not None else "group"
        actual_type = (
            "menuSeparator"
            if (control_type in ("separator", "menuSeparator") and parent_type == "menu")
            else ("separator" if control_type in ("separator", "menuSeparator") else control_type)
        )
        if not self._can_contain(parent_type, actual_type):
            messagebox.showinfo(
                "Not Allowed Here",
                f"<{actual_type}> cannot be placed inside <{parent_type}> in Office RibbonX schema.",
                parent=self,
            )
            return

        if actual_type in ("separator", "menuSeparator"):
            self._push_undo()
            target_parent = parent or self._ensure_group()
            node = RibbonNode(actual_type, self._next_unique_id(actual_type), "")
            self._insert_control_into_parent(target_parent, node)
            self._refresh_all(node)
            return

        default_lbl = f"New {node_title(actual_type)}"
        label = self.ask_text(
            f"Add {node_title(actual_type)}",
            f"{node_title(actual_type)} label:",
            initialvalue=default_lbl,
        )
        if not label or not label.strip():
            return
        label = label.strip()

        self._push_undo()
        target_parent = parent or self._ensure_group()
        node = RibbonNode(actual_type, self._next_unique_id(actual_type, label), label)

        if actual_type in ("button", "toggleButton", "menu", "splitButton"):
            if target_parent.node_type == "group":
                node.attributes["size"] = "large"
        if actual_type == "button":
            node.attributes["imageMso"] = "HappyFace"
        elif actual_type in ("dropDown", "comboBox"):
            node.attributes["sizeString"] = "WWWWWWWW"
            node.add_child(RibbonNode("item", self._next_unique_id("item", "Option1"), "Option 1"))
        elif actual_type == "editBox":
            node.attributes["sizeString"] = "WWWWWWWW"
        elif actual_type == "splitButton":
            node.label = ""
            node.add_child(RibbonNode("button", self._next_unique_id("button", label), label))
            node.add_child(RibbonNode("menu", self._next_unique_id("menu", label), ""))

        self._insert_control_into_parent(target_parent, node)
        self._refresh_all(node)
        self.set_status(f"Added {node_title(actual_type)} '{label}'")

    def add_dropdown_item(self, container: RibbonNode, label: str) -> None:
        self.prop_pane.flush()
        self._push_undo()
        item = RibbonNode("item", self._next_unique_id("item", label), label)
        container.add_child(item)
        self._refresh_all(container)

    def on_rename_node(self) -> None:
        self.prop_pane.flush()
        node = self.selected_node
        if not self._can_rename_node(node):
            return
        assert node is not None
        new_lbl = self.ask_text("Rename", "New label:", initialvalue=node.label)
        if new_lbl is not None and new_lbl.strip():
            self.apply_node_label(node, new_lbl.strip(), refresh_inspector=True)

    def on_delete_node(self) -> None:
        self.prop_pane.flush()
        if self.selected_event is not None:
            ev_node, attr_name = self.selected_event
            self.tree_pane.remove_event_row(ev_node, attr_name)
            return
        node = self.selected_node
        if not node or node.node_type == "root" or node.parent is None:
            return
        child_count = len(node.children)
        prompt = (
            f"Delete '{node.display_text()}' and its {child_count} child item(s)?"
            if child_count
            else f"Delete '{node.display_text()}'?"
        )
        if not messagebox.askyesno("Confirm Delete", prompt, parent=self):
            return
        parent = node.parent
        idx = parent.children.index(node)
        self._push_undo()
        parent.remove_child(node)
        next_sel = parent.children[min(idx, len(parent.children) - 1)] if parent.children else parent
        self._refresh_all(next_sel)
        self.set_status(f"Deleted '{node.display_text()}'")

    def delete_specific_node(self, node: RibbonNode, *, keep_selected: RibbonNode) -> None:
        self.prop_pane.flush()
        if node.parent is None:
            return
        label = node.label or node.node_id
        if not messagebox.askyesno("Confirm Delete", f"Delete item '{label}'?", parent=self):
            return
        self._push_undo()
        node.parent.remove_child(node)
        self._refresh_all(keep_selected)

    def on_move_up(self) -> None:
        self._move_selected(-1)

    def on_move_down(self) -> None:
        self._move_selected(1)

    def _move_selected(self, delta: int) -> None:
        self.prop_pane.flush()
        node = self.selected_node
        if not node or node.parent is None:
            return
        siblings = node.parent.children
        idx = siblings.index(node)
        new_idx = idx + delta
        if 0 <= new_idx < len(siblings):
            self.reorder_sibling_node(node, new_idx)

    def reorder_sibling_node(self, node: RibbonNode, new_index: int) -> None:
        self.prop_pane.flush()
        if node.parent is None:
            return
        parent = node.parent
        if parent.node_type == "splitButton" or node.node_type == "dialogBoxLauncher":
            self.set_status("Cannot reorder this structural element.", error=True)
            return
        siblings = parent.children
        if parent.node_type == "group":
            launcher_idx = next(
                (i for i, ch in enumerate(siblings) if ch.node_type == "dialogBoxLauncher"),
                None,
            )
            if launcher_idx is not None and new_index >= launcher_idx:
                new_index = launcher_idx - 1
        old_index = siblings.index(node)
        if new_index < 0 or new_index >= len(siblings) or old_index == new_index:
            return
        self._push_undo()
        siblings.pop(old_index)
        siblings.insert(new_index, node)
        self._refresh_all(node)

    def has_clipboard(self) -> bool:
        return self._clipboard_node is not None

    def on_copy_node(self) -> None:
        self.prop_pane.flush()
        node = self.selected_node
        if node and node.node_type != "root":
            self._clipboard_node = node.clone()
            self.set_status(f"Copied '{node.display_text()}'")

    def on_paste_node(self) -> None:
        self.prop_pane.flush()
        if self._clipboard_node is None:
            return
        src = self._clipboard_node
        sel = self.selected_node or self.ribbon_model

        if src.node_type == "tab":
            if "idMso" in src.attributes and any(
                t.attributes.get("idMso") == src.attributes["idMso"] for t in self.ribbon_model.children
            ):
                self.set_status(f"Built-in Tab '{src.attributes['idMso']}' already exists.", error=True)
                return
            self._push_undo()
            cloned = src.clone(used_ids=self.collect_all_ids())
            self.ribbon_model.add_child(cloned)
            self._refresh_all(cloned)
            self.set_status(f"Pasted '{cloned.display_text()}'")
            return

        if src.node_type == "group":
            self._push_undo()
            target = self._ensure_tab()
            cloned = src.clone(used_ids=self.collect_all_ids())
            target.add_child(cloned)
            self._refresh_all(cloned)
            self.set_status(f"Pasted '{cloned.display_text()}'")
            return

        if src.node_type == "item":
            target = sel if sel.node_type in ("dropDown", "comboBox", "gallery") else sel.parent
            if not target or target.node_type not in ("dropDown", "comboBox", "gallery"):
                return
            self._push_undo()
            cloned = src.clone(used_ids=self.collect_all_ids())
            target.add_child(cloned)
            self._refresh_all(cloned)
            self.set_status(f"Pasted '{cloned.display_text()}'")
            return

        explicit_target = sel if sel.node_type in ("group", "menu", "box", "buttonGroup") else None
        if explicit_target is None and sel.node_type == "splitButton":
            explicit_target = next((ch for ch in sel.children if ch.node_type == "menu"), None)
        target_type = explicit_target.node_type if explicit_target is not None else "group"

        if not self._can_contain(target_type, src.node_type):
            self.set_status(f"Cannot paste <{src.node_type}> into <{target_type}>.", error=True)
            return

        if src.node_type == "dialogBoxLauncher":
            check_grp = explicit_target or self._ancestor_of_type(sel, "group")
            if check_grp is not None and any(ch.node_type == "dialogBoxLauncher" for ch in check_grp.children):
                self.set_status("Group already has a <dialogBoxLauncher>.", error=True)
                return

        self._push_undo()
        target = explicit_target or self._ensure_group()
        cloned = src.clone(used_ids=self.collect_all_ids())
        if (
            cloned.node_type in ("button", "toggleButton", "menu", "splitButton", "gallery", "dynamicMenu")
            and target.node_type != "group"
        ):
            cloned.attributes.pop("size", None)
        self._insert_control_into_parent(target, cloned)
        self._refresh_all(cloned)
        self.set_status(f"Pasted '{cloned.display_text()}'")

    def on_duplicate_node(self) -> None:
        self.prop_pane.flush()
        node = self.selected_node
        if not node or node.parent is None:
            return
        if node.node_type == "dialogBoxLauncher" or node.parent.node_type == "splitButton":
            self.set_status("Cannot duplicate this structural element.", error=True)
            return
        if node.node_type == "tab" and "idMso" in node.attributes:
            self.set_status("Cannot duplicate a built-in Tab (idMso).", error=True)
            return
        self._push_undo()
        cloned = node.clone(used_ids=self.collect_all_ids())
        idx = node.parent.children.index(node) + 1
        self._insert_control_into_parent(node.parent, cloned, index=idx)
        self._refresh_all(cloned)
        self.set_status(f"Duplicated '{node.display_text()}'")

    def on_apply_template(self, key: str) -> None:
        self.prop_pane.flush()
        if key not in STARTER_TEMPLATES:
            return
        title, xml_str = STARTER_TEMPLATES[key]
        if self.ribbon_model.children:
            if not messagebox.askyesno(
                "Load Template",
                f"Replace current Ribbon structure with '{title}'?",
                parent=self,
            ):
                return
        model, errors = xml_to_model(xml_str)
        if errors:
            messagebox.showerror("Template Error", "\n".join(errors), parent=self)
            return
        self._push_undo()
        self.tree_pane.clear_pinned_events()
        self.ribbon_model = model
        self.xml_namespace = OFFICE_2010_NS
        first = model.children[0] if model.children else model
        self._refresh_all(first)
        self.set_status(f"Loaded template: {title}", ok=True)

    # ------------------------------------------------------------------ File I/O
    def _confirm_discard_changes(self) -> bool:
        self.prop_pane.flush()
        if not self.is_dirty():
            return True
        ans = messagebox.askyesnocancel(
            "Unsaved Changes",
            "You have unsaved changes. Save before continuing?",
            parent=self,
        )
        if ans is None:
            return False
        if ans:
            return self.on_save()
        return True

    def on_open_file(self) -> None:
        if not self._confirm_discard_changes():
            return
        last_dir = load_user_settings().get("last_directory") or os.getcwd()
        path = filedialog.askopenfilename(
            parent=self,
            title="Open Office Document",
            initialdir=last_dir if os.path.isdir(last_dir) else None,
            filetypes=_OFFICE_FILETYPES,
        )
        if path:
            self.load_office_file(path)

    def load_office_file(self, path: str) -> bool:
        try:
            pkg = read_office_package(path)
        except Exception as exc:
            messagebox.showerror("Open Failed", f"Cannot read '{os.path.basename(path)}':\n{exc}", parent=self)
            return False

        self.file_path = os.path.abspath(path)
        self.detected_host = pkg.host_app
        self.is_macro_enabled = pkg.is_macro_enabled
        self.custom_icons = dict(pkg.custom_images)
        self._undo_stack.clear()
        self._redo_stack.clear()
        self.tree_pane.clear_filter_silent()
        self.tree_pane.clear_pinned_events()
        self.selected_event = None
        if self.vba_event_pane is not None:
            self.vba_event_pane.reset_for_file()

        if pkg.xml_content.strip():
            model, errors = xml_to_model(pkg.xml_content)
            self.ribbon_model = model
            self.xml_namespace = (
                OFFICE_2007_NS
                if (pkg.xml_path == CUSTOM_UI_07_PATH or (OFFICE_2007_NS in pkg.xml_content and OFFICE_2010_NS not in pkg.xml_content))
                else OFFICE_2010_NS
            )
            if errors:
                self.set_status(f"Opened with note: {errors[0]}", error=True)
            else:
                self.set_status(f"Opened '{os.path.basename(path)}'", ok=True)
        else:
            self.ribbon_model = RibbonNode("root", "customUI")
            self.xml_namespace = OFFICE_2010_NS
            self.set_status(f"Opened '{os.path.basename(path)}' (no Custom UI yet — add a Tab or load Template)")

        add_recent_file(self.file_path)
        self._mark_saved()
        first = self.ribbon_model.children[0] if self.ribbon_model.children else self.ribbon_model
        self._refresh_all(first)
        self._schedule_auto_vba_scan()
        return True

    def _show_vba_settings(self) -> None:
        handled, enabled = ask_checkbox_win32(
            self, "VBA Settings", "When opening a macro-enabled file:",
            "Auto Scan VBA on Open", checked=self.auto_scan_vba.get(),
        )
        if not handled:
            enabled = VbaSettingsDialog(self, "VBA Settings").result
        if enabled is not None and enabled != self.auto_scan_vba.get():
            self.auto_scan_vba.set(enabled)
            self._save_auto_scan_preference()

    def _save_auto_scan_preference(self) -> None:
        settings = load_user_settings()
        settings["auto_scan_vba"] = self.auto_scan_vba.get()
        save_user_settings(settings)

    def _schedule_auto_vba_scan(self) -> None:
        self._auto_scan_generation += 1
        generation = self._auto_scan_generation
        path = self.file_path
        pane = self.vba_event_pane
        if not self.auto_scan_vba.get() or pane is None or not pane._has_macro_file():
            return

        def scan_when_idle() -> None:
            if (generation != self._auto_scan_generation or not self.auto_scan_vba.get()
                    or self.file_path != path or not pane.winfo_exists()):
                return
            if pane._busy:
                self.after(150, scan_when_idle)
                return
            pane.on_scan_vba(automatic=True)

        self.after_idle(scan_when_idle)

    def on_save(self) -> bool:
        self.prop_pane.flush()
        if not self.file_path:
            return self.on_save_as()
        return self._save_to_path(self.file_path, allow_overwrite=True)

    def on_save_as(self) -> bool:
        self.prop_pane.flush()
        if not self.file_path:
            messagebox.showinfo(
                "No Base Office File",
                "Open an existing Office file (.xlsm/.docx/.pptx) first, or use File ▸ Export XML.",
                parent=self,
            )
            return False
        ext = os.path.splitext(self.file_path)[1] or ".xlsm"
        dest = filedialog.asksaveasfilename(
            parent=self,
            title="Save Office Document As",
            initialdir=os.path.dirname(self.file_path),
            initialfile=os.path.basename(self.file_path),
            defaultextension=ext,
            filetypes=_OFFICE_FILETYPES,
        )
        if not dest:
            return False
        same = os.path.normcase(os.path.abspath(dest)) == os.path.normcase(os.path.abspath(self.file_path))
        if self._save_to_path(dest, allow_overwrite=same):
            self.file_path = os.path.abspath(dest)
            add_recent_file(self.file_path)
            self._update_chrome()
            return True
        return False

    def _ensure_backup_before_write(self, dest_path: str) -> None:
        """Verify `dest_path` is writable & unlocked before creating a first-write `.bak` backup."""
        if not os.path.isfile(dest_path):
            return
        if not os.access(dest_path, os.W_OK):
            raise PermissionError(
                f"The file '{os.path.basename(dest_path)}' is Read-Only and cannot be overwritten.\n"
                "Use Save As to choose a new file, or remove the Read-Only attribute."
            )
        is_open, app_hint = check_file_open_by_other_app(dest_path)
        if is_open:
            raise PermissionError(
                f"The file '{os.path.basename(dest_path)}' is currently open in {app_hint}.\n"
                "Please close it and try again!"
            )
        norm = os.path.normcase(os.path.abspath(dest_path))
        if norm not in self._backed_up_paths:
            create_backup_file(dest_path)
            self._backed_up_paths.add(norm)

    def _collect_all_validation_issues(self, xml_code: str) -> list[str]:
        issues = validate_ribbon_model(self.ribbon_model, self.custom_icons)
        for msg in validate_ribbon_xml(xml_code):
            if msg not in issues:
                issues.append(msg)
        return issues

    def _save_to_path(self, dest_path: str, *, allow_overwrite: bool) -> bool:
        xml_code = model_to_xml(self.ribbon_model, namespace=self.xml_namespace)
        issues = self._collect_all_validation_issues(xml_code)
        if issues:
            msg = "Validation issues detected:\n\n• " + "\n• ".join(issues[:8]) + "\n\nSave anyway?"
            if not messagebox.askyesno("Validation Warning", msg, parent=self):
                return False

        try:
            self._ensure_backup_before_write(dest_path)
            inject_office_package(
                self.file_path,
                dest_path,
                xml_code,
                self.custom_icons,
                xml_path=self.xml_part_path,
                allow_overwrite=allow_overwrite,
            )
        except Exception as exc:
            messagebox.showerror("Save Failed", str(exc), parent=self)
            self.set_status("Save failed", error=True)
            return False

        self._mark_saved()
        self._update_chrome()
        self.set_status(f"Saved '{os.path.basename(dest_path)}'", ok=True)
        return True

    def on_remove_custom_ui(self) -> None:
        if not self.file_path:
            return
        if not messagebox.askyesno(
            "Remove Custom UI",
            f"Remove all Custom UI XML and custom icons from '{os.path.basename(self.file_path)}'?",
            parent=self,
        ):
            return
        try:
            self._ensure_backup_before_write(self.file_path)
            clean_office_package(self.file_path, self.file_path, allow_overwrite=True)
        except Exception as exc:
            messagebox.showerror("Clean Failed", str(exc), parent=self)
            return

        self.ribbon_model = RibbonNode("root", "customUI")
        self.xml_namespace = OFFICE_2010_NS
        self.custom_icons.clear()
        self._undo_stack.clear()
        self._redo_stack.clear()
        self.tree_pane.clear_filter_silent()
        self.tree_pane.clear_pinned_events()
        self.selected_event = None
        if self.vba_event_pane is not None:
            self.vba_event_pane.reset_for_file()
        self._mark_saved()
        self._refresh_all(self.ribbon_model)
        self.set_status("Removed Custom UI from document", ok=True)

    def on_close_document(self) -> None:
        if not self._confirm_discard_changes():
            return
        self.file_path = ""
        self.detected_host = None
        self.is_macro_enabled = None
        self.ribbon_model = RibbonNode("root", "customUI")
        self.xml_namespace = OFFICE_2010_NS
        self.custom_icons.clear()
        self._undo_stack.clear()
        self._redo_stack.clear()
        self.tree_pane.clear_filter_silent()
        self.tree_pane.clear_pinned_events()
        self.selected_event = None
        if self.vba_event_pane is not None:
            self.vba_event_pane.reset_for_file()
        self._mark_saved()
        self._refresh_all(self.ribbon_model)
        self.set_status("Document closed")

    def on_open_in_office(self) -> None:
        self.prop_pane.flush()
        if not self.file_path:
            return
        if not os.path.isfile(self.file_path):
            messagebox.showwarning(
                "File Not Found",
                f"Cannot find '{self.file_path}' on disk.",
                parent=self,
            )
            return
        if self.is_dirty():
            ans = messagebox.askyesnocancel(
                "Unsaved Changes",
                "Save your Ribbon changes before opening in Office?",
                parent=self,
            )
            if ans is None:
                return
            if ans and not self.on_save():
                return
        try:
            os.startfile(self.file_path)  # type: ignore[attr-defined]
        except Exception as exc:
            messagebox.showerror("Open Failed", str(exc), parent=self)
            return
        self.set_status(f"Opened '{os.path.basename(self.file_path)}' in Office", ok=True)

    def _persist_window_size(self) -> None:
        try:
            w = h = None
            if self.state() == "normal":
                cur_w, cur_h = self.winfo_width(), self.winfo_height()
                if cur_w >= 700 and cur_h >= 420:
                    w, h = cur_w, cur_h
            sash_ratio = None
            pw = self.paned.winfo_width()
            if pw >= 300:
                pos = self.paned.sashpos(0)
                if 0 < pos < pw:
                    ratio = pos / pw
                    if 0.20 <= ratio <= 0.80:
                        sash_ratio = ratio
            save_window_size(w, h, sash_ratio=sash_ratio)
        except tk.TclError:
            pass

    def on_close_request(self) -> None:
        if self._confirm_discard_changes():
            self._persist_window_size()
            self.destroy()

    # ------------------------------------------------------------------ XML / VBA / Tools dialogs
    def on_import_xml(self) -> None:
        self.prop_pane.flush()
        path = filedialog.askopenfilename(
            parent=self,
            title="Import Ribbon XML",
            filetypes=[("XML Files", "*.xml"), ("All Files", "*.*")],
        )
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8-sig") as fh:
                raw = fh.read()
        except OSError as exc:
            messagebox.showerror("Import Failed", str(exc), parent=self)
            return

        model, errors = xml_to_model(raw)
        if errors:
            messagebox.showerror("XML Parse Error", "\n".join(errors), parent=self)
            return
        self._push_undo()
        self.ribbon_model = model
        self.xml_namespace = (
            OFFICE_2007_NS if (OFFICE_2007_NS in raw and OFFICE_2010_NS not in raw) else OFFICE_2010_NS
        )
        self.tree_pane.clear_filter_silent()
        first = model.children[0] if model.children else model
        self._refresh_all(first)
        self.set_status(f"Imported XML from '{os.path.basename(path)}'", ok=True)

    def on_export_xml(self) -> None:
        self.prop_pane.flush()
        path = filedialog.asksaveasfilename(
            parent=self,
            title="Export Ribbon XML",
            initialfile=self.xml_part_label,
            defaultextension=".xml",
            filetypes=[("XML Files", "*.xml"), ("All Files", "*.*")],
        )
        if not path:
            return
        xml_code = model_to_xml(self.ribbon_model, namespace=self.xml_namespace)
        try:
            with open(path, "w", encoding="utf-8") as fh:
                fh.write(xml_code)
        except OSError as exc:
            messagebox.showerror("Export Failed", str(exc), parent=self)
            return
        self.set_status(f"Exported XML to '{os.path.basename(path)}'", ok=True)

    def on_copy_xml(self) -> None:
        self.prop_pane.flush()
        xml_code = model_to_xml(self.ribbon_model, namespace=self.xml_namespace)
        self.clipboard_clear()
        self.clipboard_append(xml_code)
        self.set_status("Copied XML to clipboard", ok=True)

    def copy_event_vba_stub(self, node: RibbonNode, attr_name: str) -> None:
        macro = self.get_node_event_macro(node, attr_name)
        if not macro:
            return
        if attr_name == "onLoad" or attr_name in DYNAMIC_CALLBACK_ATTRS:
            label = "customUI" if node.node_type == "root" else (node.label or node.node_id)
            code = generate_dynamic_callback_stub(attr_name, macro, label)
        else:
            code = generate_callback_stub(macro, node.node_type, node.label or node.node_id)
        self.clipboard_clear()
        self.clipboard_append(code)
        self.set_status(f"Copied VBA stub for '{macro}'", ok=True)

    def on_copy_selected_vba_stub(self) -> None:
        self.prop_pane.flush()
        if self.selected_event is not None:
            self.copy_event_vba_stub(*self.selected_event)
            return
        node = self.selected_node
        if not node or not node.tree_macro():
            return
        macro = node.tree_macro()
        if node.node_type == "root":
            code = generate_dynamic_callback_stub("onLoad", macro, "customUI")
        elif node.node_type == "dynamicMenu":
            code = generate_dynamic_callback_stub("getContent", macro, node.label or node.node_id)
        else:
            code = generate_callback_stub(macro, node.node_type, node.label or node.node_id)
        self.clipboard_clear()
        self.clipboard_append(code)
        self.set_status(f"Copied VBA stub for '{macro}'", ok=True)

    def on_view_xml(self) -> None:
        self.prop_pane.flush()
        xml_code = model_to_xml(self.ribbon_model, namespace=self.xml_namespace)
        self._show_text_viewer(
            "xml",
            f"Ribbon XML ({self.xml_part_label})",
            xml_code,
            extra_buttons=[("Export XML...", self.on_export_xml), ("Import XML...", self.on_import_xml)],
        )

    def on_view_vba(self) -> None:
        self.prop_pane.flush()
        code = generate_vba_code(self.ribbon_model)
        self._show_text_viewer("vba", "VBA Callback Stubs", code)

    def on_scan_vba_com(self) -> None:
        self.prop_pane.flush()
        if self.vba_event_pane is not None:
            self.vba_event_pane.on_scan_vba()

    def on_validate(self) -> None:
        self.prop_pane.flush()
        xml_code = model_to_xml(self.ribbon_model, namespace=self.xml_namespace)
        issues = self._collect_all_validation_issues(xml_code)
        if not issues:
            self.set_status("Validation passed — no issues found.", ok=True)
            messagebox.showinfo("Validation Passed", "Ribbon structure and XML are valid.", parent=self)
        else:
            self.set_status(f"Validation found {len(issues)} issue(s).", error=True)
            messagebox.showwarning("Validation Issues", "• " + "\n• ".join(issues), parent=self)

    def on_manage_icons(self) -> None:
        self.prop_pane.flush()
        dlg = tk.Toplevel(self)
        dlg.withdraw()
        dlg.title("Custom Icons")
        dlg.bind("<Escape>", lambda _e: dlg.destroy())

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill="both", expand=True)

        btns = ttk.Frame(frm)
        btns.pack(side="bottom", fill="x")

        listing = ttk.Frame(frm)
        listing.pack(fill="both", expand=True, pady=(0, 8))
        style = ttk.Style(self)
        style.configure("Icons.Treeview", rowheight=max(32, int(style.lookup("Treeview", "rowheight"))))
        tree = ttk.Treeview(listing, style="Icons.Treeview", columns=("size", "used"),
                            show="tree headings", selectmode="browse")
        tree.heading("#0", text="Icon", anchor="w")
        tree.column("#0", width=240, minwidth=100)
        for column, title in (("size", "Size"), ("used", "Used")):
            tree.heading(column, text=title)
            tree.column(column, anchor="center", width=74, stretch=False)
        scrollbar = ttk.Scrollbar(listing, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        tree.pack(fill="both", expand=True)

        def compute_usage_counts() -> dict[str, int]:
            counts: dict[str, int] = {}

            def walk(n: RibbonNode) -> None:
                img = n.attributes.get("image")
                if img:
                    counts[img] = counts.get(img, 0) + 1
                for c in n.children:
                    walk(c)

            walk(self.ribbon_model)
            pb = self.ribbon_model.preserved_blocks
            snippets = [pb.get(k) for k in ("commands", "qat", "contextualTabs", "backstage") if pb.get(k)]
            if snippets:
                for icon_id in self.custom_icons:
                    token_d = f'image="{icon_id}"'
                    token_s = f"image='{icon_id}'"
                    extra = sum(s.count(token_d) + s.count(token_s) for s in snippets)
                    if extra:
                        counts[icon_id] = counts.get(icon_id, 0) + extra
            return counts

        usage_map = compute_usage_counts()
        # Keep each PhotoImage alive even when the Properties cache evicts it.
        thumbnails = {}
        for icon_id, data in sorted(self.custom_icons.items()):
            kb = max(1, len(data) // 1024)
            thumb = self.prop_pane.png_thumbnail(data)
            row = tree.insert("", "end", text=icon_id, image=thumb or "",
                              values=(f"{kb} KB", f"{usage_map.get(icon_id, 0)}x"))
            thumbnails[row] = thumb

        def select_row(index):
            rows = tree.get_children()
            if rows:
                row = rows[min(index, len(rows) - 1)]
                tree.selection_set(row)
                tree.focus(row)
                tree.see(row)

        def delete_icon() -> None:
            selection = tree.selection()
            if not selection:
                return
            row = selection[0]
            icon_id = tree.item(row, "text")
            uses = usage_map.get(icon_id, 0)
            prompt = (
                f"'{icon_id}' is referenced by {uses} control(s). Delete anyway?"
                if uses
                else f"Delete custom icon '{icon_id}'?"
            )
            if not messagebox.askyesno("Confirm Delete", prompt, parent=dlg):
                return
            self._push_undo()
            self.custom_icons.pop(icon_id, None)
            index = tree.index(row)
            tree.delete(row)
            thumbnails.pop(row)
            select_row(index)
            self._refresh_all()

        tree.bind("<Delete>", lambda _e: delete_icon())
        ttk.Button(btns, text="Delete Selected", command=delete_icon).pack(side="left")
        ttk.Button(btns, text="Close", command=dlg.destroy).pack(side="right")
        select_row(0)
        dlg.minsize(340, 200)
        self._center_dialog(dlg, width=460, height=320, modal=True)
        tree.focus_set()

    def _show_text_viewer(
        self,
        viewer_key: str,
        title: str,
        content: str,
        extra_buttons: list[tuple[str, object]] | None = None,
    ) -> None:
        existing = self._viewers.get(viewer_key)
        if existing is not None:
            dlg, txt = existing
            if dlg.winfo_exists():
                dlg.title(title)
                txt.configure(state="normal")
                txt.delete("1.0", "end")
                txt.insert("1.0", content)
                txt.configure(state="disabled")
                dlg.lift()
                dlg.focus_force()
                return
            self._viewers.pop(viewer_key, None)

        dlg = tk.Toplevel(self)
        dlg.withdraw()
        dlg.title(title)

        frm = ttk.Frame(dlg, padding=8)
        frm.pack(fill="both", expand=True)

        # Pack bottom button bar and horizontal scrollbar BEFORE the expanding text pane
        # so buttons are never clipped vertically at default or resized window heights.
        btns = ttk.Frame(frm)
        btns.pack(side="bottom", fill="x")

        sb_x = ttk.Scrollbar(frm, orient="horizontal")
        sb_x.pack(side="bottom", fill="x", pady=(0, 6))

        txt_wrap = ttk.Frame(frm)
        txt_wrap.pack(side="top", fill="both", expand=True)

        txt = tk.Text(
            txt_wrap,
            width=1,
            height=1,
            wrap="none",
            font=FONT_CODE,
            bg=C_SURFACE_CODE,
            fg=C_TEXT,
            selectbackground=C_SELECT_BG,
            selectforeground=C_TEXT,
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=C_BORDER,
            highlightcolor=C_FOCUS,
            padx=8,
            pady=6,
        )
        sb_y = ttk.Scrollbar(txt_wrap, orient="vertical", command=txt.yview)
        sb_x.configure(command=txt.xview)
        txt.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        txt.insert("1.0", content)
        txt.configure(state="disabled")

        sb_y.pack(side="right", fill="y")
        txt.pack(side="left", fill="both", expand=True)

        def copy_all() -> None:
            current = txt.get("1.0", "end-1c")
            self.clipboard_clear()
            self.clipboard_append(current)
            self.set_status(f"Copied '{dlg.title()}' to clipboard", ok=True)

        def close_dlg() -> None:
            self._viewers.pop(viewer_key, None)
            if dlg.winfo_exists():
                dlg.destroy()

        dlg.protocol("WM_DELETE_WINDOW", close_dlg)
        dlg.bind("<Escape>", lambda _e: close_dlg())
        self._viewers[viewer_key] = (dlg, txt)

        ttk.Button(btns, text="Copy All", command=copy_all).pack(side="left", padx=(0, 6))
        for lbl, fn in extra_buttons or ():
            ttk.Button(btns, text=lbl, command=fn).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Close", command=close_dlg).pack(side="right")
        dlg.minsize(420, 260)
        self._center_dialog(dlg, width=680, height=440)
        dlg.focus_set()
