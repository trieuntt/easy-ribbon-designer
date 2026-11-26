"""
Modal dialogs for custom PNG icon management, built-in Office tab settings,
dropdown item editing, imageMso search, and inline text prompts.
"""

from dataclasses import dataclass
from pathlib import Path
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from ..config import (
    C_BG_CARD,
    C_BG_WINDOW,
    C_BORDER,
    C_BORDER_FOCUS,
    C_DANGER,
    C_SEL_BG,
    C_SEL_FG,
    C_SUCCESS,
    C_TEXT_MUTED,
    C_TEXT_PRIMARY,
    C_TREE_SEL_BG,
    C_TREE_SEL_FG,
    FONT_UI_BODY,
    FONT_UI_BODY_BOLD,
    FONT_UI_HEADING,
    FONT_UI_TITLE,
    FONT_UI_TREE,
)
from ..constants import COMMON_ICONS
from ..core.vba_com import (
    UnsupportedOfficeFormatError,
    VbaComError,
    VbaProtectedError,
    VbaTrustAccessError,
)
from ..models.ribbon_node import (
    RE_NODE_ID,
    RibbonNode,
    derive_node_id,
    node_title,
    safe_xml_id,
)
from .icons import UIIconVault
from .widgets import (
    FlatSelector,
    bind_flat_entry_box,
    bind_flat_listbox_container,
    center_modal,
    create_studio_button,
    set_flat_box_error,
)

_PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"


def _collect_tree_ids(node: RibbonNode) -> set[str]:
    """Collect every node ID in the whole Ribbon tree that `node` belongs to."""
    root = node
    while root.parent is not None:
        root = root.parent
    ids: set[str] = set()
    stack = [root]
    while stack:
        cur = stack.pop()
        ids.add(cur.node_id)
        stack.extend(cur.children)
    return ids


def prompt_text_dialog(parent, title: str, prompt: str, initial_val: str = "") -> str | None:
    """Sleek modal dialog for rapid inline text editing with DPI-safe text wrapping."""
    top = tk.Toplevel(parent)
    top.withdraw()
    top.title(title)
    top.configure(bg=C_BG_WINDOW)

    card = tk.Frame(
        top, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1, padx=16, pady=12
    )
    card.pack(fill="both", expand=True, padx=10, pady=10)

    result: list[str | None] = [None]

    btn_row = tk.Frame(card, bg=C_BG_CARD)
    btn_row.pack(side="bottom", fill="x")

    lbl_prompt = tk.Label(
        card,
        text=prompt,
        font=("Segoe UI", 10, "bold"),
        bg=C_BG_CARD,
        fg=C_TEXT_PRIMARY,
        anchor="w",
        justify="left",
        wraplength=390,
    )
    lbl_prompt.pack(side="top", anchor="w", fill="x", pady=(0, 8))

    entry_card = tk.Frame(
        card,
        bg=C_BG_CARD,
        highlightbackground=C_BORDER,
        highlightcolor=C_BORDER_FOCUS,
        highlightthickness=1,
        padx=6,
        pady=4,
    )
    entry_card.pack(side="top", fill="x", pady=(0, 12))

    entry = tk.Entry(
        entry_card,
        font=("Segoe UI", 10),
        bg=C_BG_CARD,
        fg=C_TEXT_PRIMARY,
        insertbackground=C_TEXT_PRIMARY,
        selectbackground=C_SEL_BG,
        selectforeground=C_SEL_FG,
        relief="flat",
        bd=0,
        highlightthickness=0,
    )
    entry.pack(fill="both", expand=True)
    bind_flat_entry_box(entry_card, entry)
    entry.insert(0, initial_val)
    entry.select_range(0, tk.END)
    entry_card.configure(highlightbackground=C_BORDER_FOCUS)

    def on_confirm():
        result[0] = entry.get().strip()
        top.destroy()

    btn_cancel = create_studio_button(
        btn_row,
        "Cancel",
        top.destroy,
    )
    btn_cancel.pack(side="right", padx=(6, 0))

    btn_ok = create_studio_button(
        btn_row,
        "OK",
        on_confirm,
        primary=True,
    )
    btn_ok.pack(side="right")

    entry.bind("<Return>", lambda e: on_confirm())
    entry.bind("<Escape>", lambda e: top.destroy())

    top.update_idletasks()
    dlg_w = max(440, min(580, top.winfo_reqwidth() + 12))
    dlg_h = max(165, top.winfo_reqheight() + 8)
    center_modal(top, dlg_w, dlg_h)
    entry.focus_set()

    parent.wait_window(top)
    return result[0]


@dataclass
class NewNodeAnswer:
    """What the Add dialog returns."""

    label: str
    node_id: str
    position: tuple[str, str] | None = None  # e.g. ("insertAfterMso", "GroupFont")
    builtin_tab: str = ""  # idMso picked in "New Group in Built-in Tab"


def tab_position_choices(tabs) -> list[tuple[str, tuple[str, str] | None]]:
    """Where a custom tab goes: end of the Ribbon, or after / before a built-in tab."""
    choices: list[tuple[str, tuple[str, str] | None]] = [("End of the Ribbon", None)]
    choices += [(f"After {label}", ("insertAfterMso", tab_id)) for tab_id, label, *_ in tabs]
    choices += [(f"Before {label}", ("insertBeforeMso", tab_id)) for tab_id, label, *_ in tabs]
    return choices


def group_position_choices(groups) -> list[tuple[str, tuple[str, str] | None]]:
    """Where a group goes in a built-in tab: its end, or after / before a built-in group."""
    choices: list[tuple[str, tuple[str, str] | None]] = [("End of the tab", None)]
    choices += [(f"After {label}", ("insertAfterMso", gid)) for gid, label in groups]
    choices += [(f"Before {label}", ("insertBeforeMso", gid)) for gid, label in groups]
    return choices


class NewNodeDialog(tk.Toplevel):
    """
    Add dialog: [Built-in tab] + Label + XML ID [+ Position]. The ID follows the label
    (`btn_RunReport`) until the user edits it; OK stays disabled while the label is empty or
    the ID is invalid / already used. `result` is a `NewNodeAnswer` (None when cancelled).
    """

    def __init__(
        self,
        master,
        title: str,
        node_type: str,
        used_ids: set[str],
        positions: list[tuple[str, tuple[str, str] | None]] | None = None,
        builtin_tabs: list[tuple[str, str, list[tuple[str, str]]]] | None = None,
    ):
        super().__init__(master)
        self.withdraw()
        self.title(title)
        self.configure(bg=C_BG_WINDOW)
        self.result: NewNodeAnswer | None = None
        self._node_type = node_type
        self._kind = node_title(node_type)  # "Tab", "Group", "Button"... for the captions
        self._used_ids = used_ids
        self._tabs = builtin_tabs or []
        self._positions = positions or []
        self._id_follows_label = True
        self.captions: list[str] = []  # field captions in order (shown to the user)

        card = tk.Frame(
            self, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1, padx=16, pady=12
        )
        card.pack(fill="both", expand=True, padx=10, pady=10)
        self._card = card

        self.cbo_tab: FlatSelector | None = None
        if self._tabs:
            self.cbo_tab = self._combo("Built-in Tab:", [f"{label}  ({tab_id})" for tab_id, label, _g in self._tabs])
            self.cbo_tab.current(0)
            self.cbo_tab.bind("<<ComboboxSelected>>", lambda _e: self._on_tab_changed())
            self._positions = group_position_choices(self._tabs[0][2])

        ent_label = self._entry(f"{self._kind} Label:")
        ent_id = self._entry(f"{self._kind} XML ID:")
        self._entries = (ent_label, ent_id)

        self.cbo_position: FlatSelector | None = None
        if self._positions:
            caption = "Tab Position:" if node_type == "tab" else f"{self._kind} Position in Tab:"
            self.cbo_position = self._combo(caption, [text for text, _v in self._positions])
            self.cbo_position.current(0)

        self._msg = tk.Label(
            card, text="", font=("Segoe UI", 9), bg=C_BG_CARD, fg=C_TEXT_MUTED, anchor="w"
        )
        self._msg.pack(side="top", anchor="w", fill="x", pady=(0, 8))

        btn_row = tk.Frame(card, bg=C_BG_CARD)
        btn_row.pack(side="bottom", fill="x")
        create_studio_button(btn_row, "Cancel", self.destroy).pack(
            side="right", padx=(6, 0)
        )
        self._ok = create_studio_button(btn_row, "OK", self._on_confirm, primary=True)
        self._ok.pack(side="right")

        ent_label.bind("<KeyRelease>", self._on_label_change)
        ent_id.bind("<KeyRelease>", self._on_id_typed)
        for entry in (ent_label, ent_id):
            entry.bind("<Return>", self._on_confirm)
            entry.bind("<Escape>", lambda _e: self.destroy())
        self._check()
        ent_label.master.configure(highlightbackground=C_BORDER_FOCUS)

        self.update_idletasks()
        center_modal(
            self,
            max(460, min(620, self.winfo_reqwidth() + 12)),
            max(230, self.winfo_reqheight() + 8),
        )
        ent_label.focus_set()

    def _field_caption(self, caption: str) -> None:
        self.captions.append(caption)
        tk.Label(
            self._card, text=caption, font=("Segoe UI", 10, "bold"), bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY, anchor="w",
        ).pack(side="top", anchor="w", fill="x", pady=(0, 4))

    def _entry(self, caption: str) -> tk.Entry:
        self._field_caption(caption)
        box = tk.Frame(
            self._card, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightcolor=C_BORDER_FOCUS,
            highlightthickness=1, padx=6, pady=4,
        )
        box.pack(side="top", fill="x", pady=(0, 8))
        entry = tk.Entry(
            box, font=("Segoe UI", 10), bg=C_BG_CARD, fg=C_TEXT_PRIMARY,
            insertbackground=C_TEXT_PRIMARY, selectbackground=C_SEL_BG,
            selectforeground=C_SEL_FG, relief="flat", bd=0, highlightthickness=0,
        )
        entry.pack(fill="both", expand=True)
        bind_flat_entry_box(box, entry)
        return entry

    def _combo(self, caption: str, values: list[str]) -> FlatSelector:
        self._field_caption(caption)
        combo = FlatSelector(self._card, values=values, font=("Segoe UI", 10))
        combo.pack(side="top", fill="x", pady=(0, 8), ipady=2)
        return combo

    def _on_tab_changed(self) -> None:
        idx = max(0, self.cbo_tab.current())
        self._positions = group_position_choices(self._tabs[idx][2])
        if self.cbo_position is not None:
            self.cbo_position.configure(values=[text for text, _v in self._positions])
            self.cbo_position.current(0)

    def _check(self) -> bool:
        ent_label, ent_id = self._entries
        label, node_id = ent_label.get().strip(), ent_id.get().strip()
        if not label:
            msg, ok = f"Type the {self._kind} label - the XML ID is made from it.", False
        elif not node_id:
            msg, ok = "The label has no letters or digits for an ID - type an XML ID.", False
        elif not RE_NODE_ID.match(node_id):
            msg, ok = "XML ID: letters, digits and '_' only, not starting with a digit.", False
        elif node_id in self._used_ids:
            msg, ok = f"XML ID '{node_id}' is already used.", False
        else:
            msg, ok = "", True
        self._msg.config(text=msg, fg=C_TEXT_MUTED if not label else C_DANGER)
        self._ok.config(state="normal" if ok else "disabled")
        return ok

    def _on_label_change(self, _event=None) -> None:
        ent_label, ent_id = self._entries
        if self._id_follows_label:
            ent_id.delete(0, tk.END)
            ent_id.insert(0, derive_node_id(self._node_type, ent_label.get(), self._used_ids))
        self._check()

    def _on_id_typed(self, event=None) -> None:
        if event is not None and event.keysym in ("Tab", "Return", "Escape", "ISO_Left_Tab"):
            return
        # Once the user types in the ID it stops following the label (cleared -> follows again).
        self._id_follows_label = not self._entries[1].get().strip()
        if self._id_follows_label:
            self._on_label_change()
        else:
            self._check()

    def _on_confirm(self, _event=None) -> None:
        if not self._check():
            return
        position = None
        if self.cbo_position is not None:
            position = self._positions[max(0, self.cbo_position.current())][1]
        tab = self._tabs[max(0, self.cbo_tab.current())][0] if self.cbo_tab is not None else ""
        ent_label, ent_id = self._entries
        self.result = NewNodeAnswer(ent_label.get().strip(), ent_id.get().strip(), position, tab)
        self.destroy()


def prompt_label_id_dialog(
    parent,
    title: str,
    node_type: str,
    used_ids: set[str],
    positions: list[tuple[str, tuple[str, str] | None]] | None = None,
    builtin_tabs: list[tuple[str, str, list[tuple[str, str]]]] | None = None,
) -> NewNodeAnswer | None:
    """Show the Add dialog and wait for it (see `NewNodeDialog`)."""
    dlg = NewNodeDialog(parent, title, node_type, used_ids, positions, builtin_tabs)
    parent.wait_window(dlg)
    return dlg.result


class CustomIconManagerDialog(tk.Toplevel):
    """Modal dialog allowing adding, viewing, and managing custom PNG icons."""

    def __init__(self, master):
        super().__init__(master)
        self.withdraw()
        self.studio = master
        self.title("Manage Custom Icons")
        self.configure(bg=C_BG_WINDOW)
        self.minsize(440, 360)

        card = tk.Frame(
            self, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1, padx=14, pady=12
        )
        card.pack(fill="both", expand=True, padx=12, pady=12)

        tk.Label(
            card,
            text="Embedded Custom PNG Icons (customUI/images/):",
            font=("Segoe UI", 10, "bold"),
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
        ).pack(anchor="w", pady=(0, 4))

        tk.Label(
            card,
            text="PNG files with alpha transparency are embedded into the Office package on Save.\nRecommended sizes: 32x32 px for Large buttons, 16x16 px for Normal buttons.",
            font=("Segoe UI", 9),
            bg=C_BG_CARD,
            fg=C_TEXT_MUTED,
            justify="left",
            wraplength=480,  # 540px dialog minus margins: never clipped sideways
        ).pack(anchor="w", pady=(0, 8))

        list_frame = tk.Frame(card, bg=C_BG_CARD)
        list_frame.pack(fill="both", expand=True, pady=(0, 10))

        self.listbox = tk.Listbox(
            list_frame,
            font=("Segoe UI", 10),
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            selectbackground=C_TREE_SEL_BG,
            selectforeground=C_TREE_SEL_FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
            activestyle="none",
        )
        sb = ttk.Scrollbar(
            list_frame, orient="vertical", command=self.listbox.yview, style="Vertical.TScrollbar"
        )
        self.listbox.configure(yscrollcommand=sb.set)
        bind_flat_listbox_container(list_frame, self.listbox)

        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        # Packed before the list so the list (not the buttons) shrinks when space runs out.
        btn_bar = tk.Frame(card, bg=C_BG_CARD)
        btn_bar.pack(side="bottom", fill="x", before=list_frame)

        btn_add = create_studio_button(
            btn_bar,
            "Import PNG...",
            self.on_add_png,
            primary=True,
        )
        btn_add.pack(side="left", padx=(0, 6))

        btn_del = create_studio_button(
            btn_bar,
            "Delete Icon",
            self.on_delete_icon,
        )
        btn_del.pack(side="left")

        self._lbl_status = tk.Label(
            btn_bar, text="", font=FONT_UI_BODY_BOLD, bg=C_BG_CARD, fg=C_SUCCESS, anchor="w"
        )
        self._lbl_status.pack(side="left", fill="x", expand=True, padx=(10, 6))

        btn_close = create_studio_button(
            btn_bar,
            "Close",
            self.destroy,
        )
        btn_close.pack(side="right")

        self.refresh_list()
        self.update_idletasks()
        center_modal(self, 540, 480, resizable=True)

    def refresh_list(self):
        self.listbox.delete(0, tk.END)
        for icon_id, data in sorted(self.studio.custom_icons.items()):
            size_kb = len(data) / 1024
            self.listbox.insert(tk.END, f"{icon_id}  ({size_kb:.1f} KB)")

    def on_add_png(self):
        p = filedialog.askopenfilename(
            parent=self,
            title="Select PNG Image",
            filetypes=[("PNG Images", "*.png"), ("All Files", "*.*")],
        )
        if not p:
            return

        stem = Path(p).stem
        default_id = safe_xml_id(stem, prefix="img")
        icon_id = prompt_text_dialog(
            self, "Icon ID", "Enter unique ID for this image (image attribute):", default_id
        )
        if not icon_id:
            return

        icon_id = safe_xml_id(icon_id)
        if icon_id in self.studio.custom_icons:
            replace = messagebox.askyesno(
                "Duplicate Icon ID",
                f"A custom icon with ID '{icon_id}' already exists.\n\n"
                "Do you want to overwrite it with the new PNG image?",
                icon="warning",
                default="no",
                parent=self,
            )
            if not replace:
                return
        with open(p, "rb") as f:
            data = f.read()
        if not data.startswith(_PNG_SIGNATURE):
            messagebox.showerror(
                "Not a PNG Image",
                f"'{Path(p).name}' is not a PNG file.\n"
                "Office custom icons are stored as PNG - please convert it to PNG first.",
                parent=self,
            )
            return

        self.studio.register_custom_icon(icon_id, data)
        self.refresh_list()
        self._lbl_status.config(text=f"Imported '{icon_id}'", fg=C_SUCCESS)

    def on_delete_icon(self):
        sel = self.listbox.curselection()
        if not sel:
            messagebox.showwarning("Notice", "Please select an icon to delete.")
            return

        line = self.listbox.get(sel[0])
        icon_id = line.split()[0]
        if messagebox.askyesno("Confirm Delete", f"Delete custom icon: '{icon_id}'?"):
            self.studio.remove_custom_icon(icon_id)
            self.refresh_list()


class DropdownItemsDialog(tk.Toplevel):
    """Modal dialog allowing rapid editing of items within a `<dropDown>` control."""

    def __init__(self, master, dropdown_node: RibbonNode, on_update=None):
        super().__init__(master)
        self.withdraw()
        self.node = dropdown_node
        self.on_update = on_update
        self.title(f"Manage Dropdown Items: {self.node.label or self.node.node_id}")
        self.configure(bg=C_BG_WINDOW)
        self.minsize(360, 320)

        card = tk.Frame(
            self, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1, padx=14, pady=12
        )
        card.pack(fill="both", expand=True, padx=12, pady=12)

        tk.Label(
            card,
            text='Dropdown Option Items (<item id="..." label="..."/>):',
            font=("Segoe UI", 10, "bold"),
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
        ).pack(anchor="w", pady=(0, 6))

        list_frame = tk.Frame(card, bg=C_BG_CARD)
        list_frame.pack(fill="both", expand=True, pady=(0, 8))

        self.listbox = tk.Listbox(
            list_frame,
            font=("Segoe UI", 10),
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            selectbackground=C_TREE_SEL_BG,
            selectforeground=C_TREE_SEL_FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
            activestyle="none",
        )
        sb = ttk.Scrollbar(
            list_frame, orient="vertical", command=self.listbox.yview, style="Vertical.TScrollbar"
        )
        self.listbox.configure(yscrollcommand=sb.set)
        bind_flat_listbox_container(list_frame, self.listbox)

        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        # Packed before the list so the list (not the buttons) shrinks when space runs out.
        btn_row = tk.Frame(card, bg=C_BG_CARD)
        btn_row.pack(side="bottom", fill="x", before=list_frame)

        btn_add = create_studio_button(
            btn_row,
            "Add Item...",
            self.on_add_item,
            primary=True,
        )
        btn_add.pack(side="left", padx=(0, 6))

        btn_del = create_studio_button(
            btn_row,
            "Delete",
            self.on_delete_item,
        )
        btn_del.pack(side="left")

        btn_close = create_studio_button(
            btn_row,
            "Close",
            self.destroy,
        )
        btn_close.pack(side="right")

        self.refresh_list()
        self.update_idletasks()
        center_modal(self, 420, 420, resizable=True)

    def refresh_list(self):
        self.listbox.delete(0, tk.END)
        for child in self.node.children:
            self.listbox.insert(tk.END, f"{child.label or child.node_id}  (ID: {child.node_id})")

    def on_add_item(self):
        cnt = len(self.node.children) + 1
        val = prompt_text_dialog(self, "New Item", "Item Label:", f"Option {cnt}")
        if val:
            # Always scope item IDs to their dropdown and de-duplicate across the whole tree:
            # IDs must be unique document-wide or Save is blocked.
            dd_part = safe_xml_id(self.node.node_id, prefix="id")  # idQ values contain ':'
            base_id = f"it_{dd_part}_{safe_xml_id(val, prefix='')}"
            used_ids = _collect_tree_ids(self.node)
            item_id, n = base_id, 2
            while item_id in used_ids:
                item_id, n = f"{base_id}_{n}", n + 1
            item_node = RibbonNode("item", item_id, val)
            self.node.add_child(item_node)
            self.refresh_list()
            if self.on_update:
                self.on_update()

    def on_delete_item(self):
        sel = self.listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        if idx < len(self.node.children):
            self.node.remove_child(self.node.children[idx])
            self.refresh_list()
            if self.on_update:
                self.on_update()


class IconPickerDialog(tk.Toplevel):
    """Modal dialog allowing preset search or direct custom `imageMso` name entry."""

    def __init__(self, master, current_icon: str = "", on_select=None):
        super().__init__(master)
        self.withdraw()
        self.title("Select or Enter Office Icon (imageMso)")
        self.configure(bg=C_BG_WINDOW)
        self.selected_icon = current_icon
        self.on_select = on_select

        card = tk.Frame(
            self, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1, padx=14, pady=12
        )
        card.pack(fill="both", expand=True, padx=12, pady=12)

        tk.Label(
            card,
            text="Search 200+ preset icons or type any custom imageMso name:",
            font=("Segoe UI", 10, "bold"),
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            anchor="w",
            justify="left",
            wraplength=375,
        ).pack(side="top", anchor="w", fill="x", pady=(0, 6))

        search_card = tk.Frame(
            card,
            bg=C_BG_CARD,
            highlightbackground=C_BORDER,
            highlightcolor=C_BORDER_FOCUS,
            highlightthickness=1,
            padx=6,
            pady=4,
        )
        search_card.pack(side="top", fill="x", pady=(0, 4))
        self._search_card = search_card

        self._search_icon = UIIconVault.get_photos(16)["search"]
        tk.Label(search_card, image=self._search_icon, bg=C_BG_CARD).pack(
            side="left", padx=(0, 6)
        )

        self.ent_search = tk.Entry(
            search_card,
            font=FONT_UI_TREE,
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            insertbackground=C_TEXT_PRIMARY,
            selectbackground=C_SEL_BG,
            selectforeground=C_SEL_FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
        )
        self.ent_search.pack(side="left", fill="both", expand=True)
        bind_flat_entry_box(search_card, self.ent_search)
        self.ent_search.bind("<KeyRelease>", self._on_filter)
        self.ent_search.bind("<Return>", lambda e: self._on_ok())

        self._lbl_err = tk.Label(
            card, text="", font=FONT_UI_BODY, bg=C_BG_CARD, fg=C_DANGER, anchor="w"
        )
        self._lbl_err.pack(side="top", anchor="w", fill="x", pady=(0, 4))

        # Fixed bottom button bar packed before list so list shrinks cleanly
        btn_row = tk.Frame(card, bg=C_BG_CARD)
        btn_row.pack(side="bottom", fill="x")

        btn_cancel = create_studio_button(
            btn_row,
            "Cancel",
            self.destroy,
        )
        btn_cancel.pack(side="right", padx=(6, 0))

        btn_select = create_studio_button(
            btn_row,
            "Select Icon",
            self._on_ok,
            primary=True,
        )
        btn_select.pack(side="right")

        list_frame = tk.Frame(card, bg=C_BG_CARD)
        list_frame.pack(side="top", fill="both", expand=True, pady=(0, 10))

        self.listbox = tk.Listbox(
            list_frame,
            font=("Segoe UI", 10),
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            selectbackground=C_TREE_SEL_BG,
            selectforeground=C_TREE_SEL_FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
            activestyle="none",
        )
        sb = ttk.Scrollbar(
            list_frame, orient="vertical", command=self.listbox.yview, style="Vertical.TScrollbar"
        )
        self.listbox.configure(yscrollcommand=sb.set)
        bind_flat_listbox_container(list_frame, self.listbox)

        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.listbox.bind("<Double-Button-1>", lambda e: self._on_ok())

        self._populate_list(COMMON_ICONS)
        if current_icon and current_icon in COMMON_ICONS:
            idx = COMMON_ICONS.index(current_icon)
            self.listbox.selection_set(idx)
            self.listbox.see(idx)
        elif current_icon:
            self.ent_search.insert(0, current_icon)
            self.ent_search.select_range(0, tk.END)
            self._on_filter()

        self.bind("<Escape>", lambda e: self.destroy())
        self.update_idletasks()
        center_modal(self, 430, 480, resizable=True)
        self.ent_search.focus_set()
        self.minsize(360, 340)
        search_card.configure(highlightbackground=C_BORDER_FOCUS)
        self.ent_search.focus_set()

    def _populate_list(self, items):
        self.listbox.delete(0, tk.END)
        for item in items:
            self.listbox.insert(tk.END, item)

    def _on_filter(self, event=None):
        set_flat_box_error(self._search_card, False)
        self._lbl_err.config(text="")
        query = self.ent_search.get().strip().lower()
        if not query:
            self._populate_list(COMMON_ICONS)
        else:
            self._populate_list([i for i in COMMON_ICONS if query in i.lower()])

    def _on_ok(self):
        sel = self.listbox.curselection()
        if sel:
            chosen = self.listbox.get(sel[0])
        else:
            typed = self.ent_search.get().strip()
            if not typed:
                set_flat_box_error(self._search_card, True)
                self._lbl_err.config(text="Select a preset icon or type an imageMso name.")
                return
            if " " in typed or any(ch in typed for ch in ('"', "'", "<", ">", "&")):
                set_flat_box_error(self._search_card, True)
                self._lbl_err.config(text='imageMso name cannot contain spaces or < > & " \' characters.')
                return
            chosen = typed

        self.selected_icon = chosen
        if self.on_select:
            self.on_select(chosen)
        self.destroy()


def show_vba_scan_error(parent, exc: Exception) -> None:
    """Display a categorized dialog for COM VBA inspection errors."""
    if isinstance(exc, UnsupportedOfficeFormatError):
        messagebox.showwarning("Macro-Free Format", str(exc), parent=parent)
    elif isinstance(exc, VbaTrustAccessError):
        messagebox.showwarning("Trust Center Setting Required", str(exc), parent=parent)
    elif isinstance(exc, VbaProtectedError):
        messagebox.showwarning("VBA Project Password-Locked", str(exc), parent=parent)
    elif isinstance(exc, VbaComError):
        messagebox.showerror("COM VBA Scan Error", str(exc), parent=parent)
    else:
        messagebox.showerror("Unexpected Error", str(exc), parent=parent)


def run_vba_scan_async(widget, target_path: str, scan_fn, on_success, on_error) -> None:
    """
    Execute a COM scan in a daemon thread and deliver the result on the Tk main thread
    via `queue.Queue` + main-thread `after()` polling (no cross-thread Tcl calls).
    """
    result_queue: queue.Queue[tuple[bool, object]] = queue.Queue(maxsize=1)

    def worker() -> None:
        try:
            snap = scan_fn(target_path)
            result_queue.put((True, snap))
        except Exception as exc:
            result_queue.put((False, exc))

    def poll() -> None:
        try:
            if not widget.winfo_exists():
                return
        except tk.TclError:
            return
        try:
            ok, payload = result_queue.get_nowait()
        except queue.Empty:
            try:
                widget.after(30, poll)
            except tk.TclError:
                pass
            return

        if ok:
            on_success(payload)
        else:
            on_error(payload)

    threading.Thread(target=worker, daemon=True).start()
    try:
        widget.after(30, poll)
    except tk.TclError:
        pass


def show_vba_stub_dialog(
    parent,
    stub_code: str,
    title: str = "VBA Callback Stub",
    node_label: str = "",
    on_open_macro_manager=None,
) -> None:
    """Popup modal dialog displaying generated VBA callback stub(s) with copy & Macro Manager access."""
    from .code_panes import build_code_editor_surface

    top = tk.Toplevel(parent)
    top.withdraw()
    top.title(title)
    top.configure(bg=C_BG_WINDOW)
    top.transient(parent)
    top.resizable(True, True)
    top.minsize(640, 400)

    card = tk.Frame(
        top, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1, padx=16, pady=12
    )
    card.pack(fill="both", expand=True, padx=10, pady=10)

    header_lbl = tk.Label(
        card,
        text=f"VBA Callback Stub: {node_label}" if node_label else title,
        font=("Segoe UI", 11, "bold"),
        bg=C_BG_CARD,
        fg=C_TEXT_PRIMARY,
        anchor="w",
    )
    header_lbl.pack(fill="x", pady=(0, 4))

    hint_lbl = tk.Label(
        card,
        text="Copy and paste into a Standard Module in your Office VBA Editor (Alt+F11).",
        font=("Segoe UI", 9),
        bg=C_BG_CARD,
        fg=C_TEXT_MUTED,
        anchor="w",
    )
    hint_lbl.pack(fill="x", pady=(0, 10))

    txt_frame = tk.Frame(card, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1)
    txt_frame.pack(fill="both", expand=True, pady=(0, 12))

    txt_code, code_gutter, highlighter = build_code_editor_surface(
        txt_frame, language="vba", readonly=True, height=18
    )
    txt_code.config(state="normal")
    txt_code.insert("1.0", stub_code)
    highlighter.highlight()
    txt_code.config(state="disabled")
    code_gutter.schedule_redraw()

    btn_row = tk.Frame(card, bg=C_BG_CARD)
    btn_row.pack(fill="x", side="bottom")

    status_var = tk.StringVar(value="")
    status_lbl = tk.Label(
        btn_row, textvariable=status_var, font=("Segoe UI", 9, "bold"), fg=C_SUCCESS, bg=C_BG_CARD
    )
    status_lbl.pack(side="left")

    def on_copy():
        top.clipboard_clear()
        top.clipboard_append(stub_code)
        status_var.set("Copied to clipboard!")

    btn_close = create_studio_button(btn_row, "Close", top.destroy)
    btn_close.pack(side="right", padx=(6, 0))

    btn_copy = create_studio_button(btn_row, "Copy to Clipboard", on_copy, primary=True)
    btn_copy.pack(side="right")

    open_mgr = on_open_macro_manager
    if open_mgr is None and callable(getattr(parent, "open_macro_manager", None)):
        open_mgr = parent.open_macro_manager
    if open_mgr is not None:
        def _on_macro_manager() -> None:
            top.destroy()
            open_mgr()

        btn_macro_mgr = create_studio_button(btn_row, "Macro Manager...", _on_macro_manager)
        btn_macro_mgr.pack(side="right", padx=(0, 6))

    top.bind("<Escape>", lambda _e: top.destroy())
    top.update_idletasks()
    center_modal(top, 760, 520, resizable=True)
    parent.wait_window(top)

