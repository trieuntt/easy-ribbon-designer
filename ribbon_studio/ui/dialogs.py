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
    C_WARNING,
)
from ..constants import COMMON_ICONS
from ..core.vba_com import (
    UnsupportedOfficeFormatError,
    VbaComError,
    VbaModuleInfo,
    VbaProcedureInfo,
    VbaProtectedError,
    VbaSignatureUpdatePlan,
    VbaTrustAccessError,
    plan_vba_signature_update,
)
from ..models.ribbon_node import (
    RE_NODE_ID,
    RibbonNode,
    derive_node_id,
    macro_attr_key,
    node_title,
    safe_xml_id,
)
from .icons import UIIconVault
from .widgets import bind_flat_combobox, center_modal, create_studio_button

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
        selectbackground=C_SEL_BG,
        selectforeground=C_SEL_FG,
        relief="flat",
        bd=0,
        highlightthickness=0,
    )
    entry.pack(fill="both", expand=True)
    entry.insert(0, initial_val)
    entry.select_range(0, tk.END)
    entry.focus_set()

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
    )
    btn_ok.pack(side="right")

    entry.bind("<Return>", lambda e: on_confirm())
    entry.bind("<Escape>", lambda e: top.destroy())

    top.update_idletasks()
    dlg_w = max(440, min(580, top.winfo_reqwidth() + 12))
    dlg_h = max(165, top.winfo_reqheight() + 8)
    center_modal(top, dlg_w, dlg_h)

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

        self.cbo_tab: ttk.Combobox | None = None
        if self._tabs:
            self.cbo_tab = self._combo("Built-in Tab:", [f"{label}  ({tab_id})" for tab_id, label, _g in self._tabs])
            self.cbo_tab.current(0)
            self.cbo_tab.bind("<<ComboboxSelected>>", lambda _e: self._on_tab_changed())
            self._positions = group_position_choices(self._tabs[0][2])

        ent_label = self._entry(f"{self._kind} Label:")
        ent_id = self._entry(f"{self._kind} XML ID:")
        self._entries = (ent_label, ent_id)

        self.cbo_position: ttk.Combobox | None = None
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
        self._ok = create_studio_button(btn_row, "OK", self._on_confirm)
        self._ok.pack(side="right")

        ent_label.bind("<KeyRelease>", self._on_label_change)
        ent_id.bind("<KeyRelease>", self._on_id_typed)
        for entry in (ent_label, ent_id):
            entry.bind("<Return>", self._on_confirm)
            entry.bind("<Escape>", lambda _e: self.destroy())
        self._check()
        ent_label.focus_set()

        self.update_idletasks()
        center_modal(
            self,
            max(460, min(620, self.winfo_reqwidth() + 12)),
            max(230, self.winfo_reqheight() + 8),
        )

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
            box, font=("Segoe UI", 10), bg=C_BG_CARD, fg=C_TEXT_PRIMARY, selectbackground=C_SEL_BG,
            selectforeground=C_SEL_FG, relief="flat", bd=0, highlightthickness=0,
        )
        entry.pack(fill="both", expand=True)
        return entry

    def _combo(self, caption: str, values: list[str]) -> ttk.Combobox:
        self._field_caption(caption)
        combo = ttk.Combobox(
            self._card, values=values, font=("Segoe UI", 10), state="readonly", style="TCombobox"
        )
        combo.pack(side="top", fill="x", pady=(0, 8), ipady=1)
        bind_flat_combobox(combo)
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
        self.studio = master
        self.title("Manage Custom Icons")
        self.configure(bg=C_BG_WINDOW)
        center_modal(self, 540, 480)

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
            highlightbackground=C_BORDER,
            highlightthickness=1,
            activestyle="none",
        )
        sb = ttk.Scrollbar(
            list_frame, orient="vertical", command=self.listbox.yview, style="Vertical.TScrollbar"
        )
        self.listbox.configure(yscrollcommand=sb.set)

        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        # Packed before the list so the list (not the buttons) shrinks when space runs out.
        btn_bar = tk.Frame(card, bg=C_BG_CARD)
        btn_bar.pack(side="bottom", fill="x", before=list_frame)

        btn_add = create_studio_button(
            btn_bar,
            "Import PNG...",
            self.on_add_png,
        )
        btn_add.pack(side="left", padx=(0, 6))

        btn_del = create_studio_button(
            btn_bar,
            "Delete Icon",
            self.on_delete_icon,
        )
        btn_del.pack(side="left")

        btn_close = create_studio_button(
            btn_bar,
            "Close",
            self.destroy,
        )
        btn_close.pack(side="right")

        self.refresh_list()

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
        messagebox.showinfo("Imported", f"Successfully registered custom icon: '{icon_id}'!")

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
        self.node = dropdown_node
        self.on_update = on_update
        self.title(f"Manage Dropdown Items: {self.node.label or self.node.node_id}")
        self.configure(bg=C_BG_WINDOW)
        center_modal(self, 420, 420)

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
            highlightbackground=C_BORDER,
            highlightthickness=1,
            activestyle="none",
        )
        sb = ttk.Scrollbar(
            list_frame, orient="vertical", command=self.listbox.yview, style="Vertical.TScrollbar"
        )
        self.listbox.configure(yscrollcommand=sb.set)

        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        # Packed before the list so the list (not the buttons) shrinks when space runs out.
        btn_row = tk.Frame(card, bg=C_BG_CARD)
        btn_row.pack(side="bottom", fill="x", before=list_frame)

        btn_add = create_studio_button(
            btn_row,
            "Add Item...",
            self.on_add_item,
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
            card, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1, padx=6, pady=4
        )
        search_card.pack(side="top", fill="x", pady=(0, 8))

        self.ent_search = tk.Entry(
            search_card,
            font=("Segoe UI", 10),
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            selectbackground=C_SEL_BG,
            selectforeground=C_SEL_FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
        )
        self.ent_search.pack(fill="both", expand=True)
        self.ent_search.bind("<KeyRelease>", self._on_filter)
        self.ent_search.bind("<Return>", lambda e: self._on_ok())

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
            highlightbackground=C_BORDER,
            highlightthickness=1,
            activestyle="none",
        )
        sb = ttk.Scrollbar(
            list_frame, orient="vertical", command=self.listbox.yview, style="Vertical.TScrollbar"
        )
        self.listbox.configure(yscrollcommand=sb.set)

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
        center_modal(self, 430, 480, resizable=True)
        self.minsize(360, 340)
        self.ent_search.focus_set()

    def _populate_list(self, items):
        self.listbox.delete(0, tk.END)
        for item in items:
            self.listbox.insert(tk.END, item)

    def _on_filter(self, event=None):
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
            if not typed or " " in typed or any(ch in typed for ch in ('"', "'", "<", ">", "&")):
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
    parent, stub_code: str, title: str = "VBA Callback Stub", node_label: str = ""
) -> None:
    """Popup modal dialog displaying a generated VBA callback stub for copying."""
    top = tk.Toplevel(parent)
    top.title(title)
    top.configure(bg=C_BG_WINDOW)
    top.transient(parent)
    top.resizable(True, True)

    card = tk.Frame(
        top, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1, padx=16, pady=12
    )
    card.pack(fill="both", expand=True, padx=10, pady=10)

    header_lbl = tk.Label(
        card,
        text=f"VBA Callback Stub: {node_label}" if node_label else "VBA Callback Stub",
        font=("Segoe UI", 11, "bold"),
        bg=C_BG_CARD,
        fg=C_TEXT_PRIMARY,
        anchor="w",
    )
    header_lbl.pack(fill="x", pady=(0, 4))

    hint_lbl = tk.Label(
        card,
        text="Copy and paste this procedure into a Standard Module in your Office VBA Editor (Alt+F11).",
        font=("Segoe UI", 9),
        bg=C_BG_CARD,
        fg=C_TEXT_MUTED,
        anchor="w",
    )
    hint_lbl.pack(fill="x", pady=(0, 10))

    txt_frame = tk.Frame(card, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1)
    txt_frame.pack(fill="both", expand=True, pady=(0, 12))

    txt_code = tk.Text(
        txt_frame,
        font=("Consolas", 10),
        bg="#f8fafc",
        fg=C_TEXT_PRIMARY,
        bd=0,
        padx=10,
        pady=8,
        wrap="none",
    )
    txt_code.insert("1.0", stub_code)
    txt_code.config(state="disabled")
    txt_code.pack(fill="both", expand=True)

    btn_row = tk.Frame(card, bg=C_BG_CARD)
    btn_row.pack(fill="x", side="bottom")

    status_var = tk.StringVar(value="")
    status_lbl = tk.Label(
        btn_row, textvariable=status_var, font=("Segoe UI", 9, "bold"), fg="#15803d", bg=C_BG_CARD
    )
    status_lbl.pack(side="left")

    def on_copy():
        top.clipboard_clear()
        top.clipboard_append(stub_code)
        status_var.set("Copied to clipboard!")

    btn_close = create_studio_button(btn_row, "Close", top.destroy)
    btn_close.pack(side="right", padx=(6, 0))

    btn_copy = create_studio_button(btn_row, "Copy to Clipboard", on_copy)
    btn_copy.pack(side="right")

    top.bind("<Escape>", lambda _e: top.destroy())
    top.update_idletasks()
    center_modal(top, 580, 360)
    parent.wait_window(top)


class AssignMacroDialog(tk.Toplevel):
    """
    Compact popup dialog to select and assign a VBA callback Sub to a control.
    Features:
    - 1 dropdown to choose the VBA Standard Module.
    - Compact scrollable list of Subs in that module with status badges.
    - 1-click 'Assign' button (or Enter / double-click) handling signature validation.
    """

    def __init__(self, master, node: RibbonNode, snapshot):
        super().__init__(master)
        self.studio = master
        self.node = node
        self.snapshot = snapshot
        self.title(f"Assign Macro: {node.label or node.node_id}")
        self.configure(bg=C_BG_WINDOW)
        self.transient(master)
        self.resizable(False, False)

        self._attr_key = macro_attr_key(node.node_type)
        self._cur_macro = node.attributes.get(self._attr_key, "").strip()

        # Filter standard modules
        self._modules = [m for m in snapshot.modules if m.module_type == 1]
        self._module_map = {m.name: m for m in self._modules}
        self._current_procs: list[tuple[VbaProcedureInfo, VbaSignatureUpdatePlan]] = []

        card = tk.Frame(
            self, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1, padx=14, pady=12
        )
        card.pack(fill="both", expand=True, padx=10, pady=10)

        # Header info
        hdr_frame = tk.Frame(card, bg=C_BG_CARD)
        hdr_frame.pack(fill="x", pady=(0, 8))

        lbl_title = tk.Label(
            hdr_frame,
            text=f"{node_title(node.node_type)}: {node.label or node.node_id}",
            font=("Segoe UI", 10, "bold"),
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            anchor="w",
        )
        lbl_title.pack(side="left")

        cur_text = f"Current: {self._cur_macro}" if self._cur_macro else "Current: (None)"
        lbl_cur = tk.Label(
            hdr_frame,
            text=cur_text,
            font=("Segoe UI", 9, "italic"),
            bg=C_BG_CARD,
            fg=C_SUCCESS if self._cur_macro else C_TEXT_MUTED,
            anchor="e",
        )
        lbl_cur.pack(side="right")

        # Row 1: Module Dropdown
        mod_row = tk.Frame(card, bg=C_BG_CARD)
        mod_row.pack(fill="x", pady=(0, 6))

        tk.Label(
            mod_row,
            text="Module:",
            font=("Segoe UI", 9, "bold"),
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            width=8,
            anchor="w",
        ).pack(side="left")

        mod_names = list(self._module_map.keys())
        self.cbo_module = ttk.Combobox(
            mod_row,
            values=mod_names,
            state="readonly",
            font=("Segoe UI", 9),
            style="TCombobox",
        )
        self.cbo_module.pack(side="left", fill="x", expand=True)
        bind_flat_combobox(self.cbo_module)
        self.cbo_module.bind("<<ComboboxSelected>>", self._on_module_selected)

        # Row 2: Sub listbox with scrollbar
        list_container = tk.Frame(
            card, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1
        )
        list_container.pack(fill="both", expand=True, pady=(0, 6))

        self.scrollbar = ttk.Scrollbar(list_container, orient="vertical")
        self.lst_subs = tk.Listbox(
            list_container,
            font=("Segoe UI", 10),
            bd=0,
            highlightthickness=0,
            activestyle="none",
            selectbackground=C_SEL_BG,
            selectforeground=C_SEL_FG,
            yscrollcommand=self.scrollbar.set,
            height=8,
        )
        self.scrollbar.config(command=self.lst_subs.yview)
        self.scrollbar.pack(side="right", fill="y")
        self.lst_subs.pack(side="left", fill="both", expand=True)

        self.lst_subs.bind("<<ListboxSelect>>", self._on_sub_selected)
        self.lst_subs.bind("<Double-Button-1>", lambda _e: self._on_assign())
        self.lst_subs.bind("<Return>", lambda _e: self._on_assign())

        # Row 3: Status / Signature hint bar
        self.lbl_sig_hint = tk.Label(
            card,
            text="Select a Sub to review its signature compatibility.",
            font=("Segoe UI", 9),
            bg=C_BG_CARD,
            fg=C_TEXT_MUTED,
            anchor="w",
        )
        self.lbl_sig_hint.pack(fill="x", pady=(0, 10))

        # Row 4: Buttons
        btn_row = tk.Frame(card, bg=C_BG_CARD)
        btn_row.pack(fill="x", side="bottom")

        btn_cancel = create_studio_button(btn_row, "Cancel", self.destroy)
        btn_cancel.pack(side="right", padx=(6, 0))

        self.btn_assign = create_studio_button(btn_row, "Assign", self._on_assign)
        self.btn_assign.pack(side="right")
        self.btn_assign.config(state="disabled")

        self.bind("<Escape>", lambda _e: self.destroy())

        init_mod_idx = 0
        init_sub_idx = -1
        if self._cur_macro:
            for m_idx, mod in enumerate(self._modules):
                for s_idx, proc in enumerate(mod.procedures):
                    if (
                        proc.kind == "Sub"
                        and not proc.name.startswith("_")
                        and (
                            self._cur_macro.lower() == proc.name.lower()
                            or self._cur_macro.lower() == f"{mod.name}.{proc.name}".lower()
                        )
                    ):
                        init_mod_idx = m_idx
                        init_sub_idx = s_idx
                        break

        if mod_names:
            self.cbo_module.current(init_mod_idx)
            self._populate_subs(mod_names[init_mod_idx], select_sub_idx=init_sub_idx)
        else:
            self.lst_subs.insert(tk.END, "(No standard VBA modules found)")
            self.lbl_sig_hint.config(text="No standard modules found in VBA Project.", fg=C_DANGER)

        self.update_idletasks()
        center_modal(self, 460, 340)

    def _populate_subs(self, module_name: str, select_sub_idx: int = -1) -> None:
        self.lst_subs.delete(0, tk.END)
        self._current_procs.clear()
        mod = self._module_map.get(module_name)
        if not mod:
            self.btn_assign.config(state="disabled")
            return

        subs = [p for p in mod.procedures if p.kind == "Sub" and not p.name.startswith("_")]
        if not subs:
            self.lst_subs.insert(tk.END, "(No Subs in this module)")
            self.lst_subs.itemconfig(0, fg=C_TEXT_MUTED)
            self.btn_assign.config(state="disabled")
            self.lbl_sig_hint.config(text="No valid Sub procedures found in this module.", fg=C_TEXT_MUTED)
            return

        match_idx = -1
        for i, proc in enumerate(subs):
            plan = plan_vba_signature_update(proc, self.node.node_type, mod.source_code)
            self._current_procs.append((proc, plan))
            is_assigned = (
                self._cur_macro.lower() == proc.name.lower()
                or self._cur_macro.lower() == f"{mod.name}.{proc.name}".lower()
            )
            if is_assigned:
                display = f"✔  {proc.name} (currently assigned)"
                match_idx = i
            elif plan.already_compatible:
                display = f"   {proc.name}"
            elif plan.can_update:
                display = f"⚠  {proc.name} (needs signature update)"
            else:
                display = f"✕  {proc.name} (incompatible)"

            self.lst_subs.insert(tk.END, display)
            if is_assigned:
                self.lst_subs.itemconfig(i, fg=C_SUCCESS)
            elif plan.already_compatible:
                self.lst_subs.itemconfig(i, fg=C_TEXT_PRIMARY)
            elif plan.can_update:
                self.lst_subs.itemconfig(i, fg=C_WARNING)
            else:
                self.lst_subs.itemconfig(i, fg=C_DANGER)

        target_idx = (
            select_sub_idx
            if 0 <= select_sub_idx < len(subs)
            else (match_idx if match_idx >= 0 else 0)
        )
        self.lst_subs.selection_set(target_idx)
        self.lst_subs.activate(target_idx)
        self.lst_subs.see(target_idx)
        self._on_sub_selected()

    def _on_module_selected(self, _event=None) -> None:
        mod_name = self.cbo_module.get()
        self._populate_subs(mod_name)

    def _on_sub_selected(self, _event=None) -> None:
        sel = self.lst_subs.curselection()
        if not sel or not self._current_procs or sel[0] >= len(self._current_procs):
            self.btn_assign.config(state="disabled")
            return
        proc, plan = self._current_procs[sel[0]]
        if plan.already_compatible:
            self.lbl_sig_hint.config(
                text=f"✓ Signature compatible: Sub {proc.name}({proc.params})",
                fg=C_SUCCESS,
            )
            self.btn_assign.config(state="normal")
        elif plan.can_update:
            self.lbl_sig_hint.config(
                text="⚠ Declaration needs Ribbon parameters. Assign will offer to update it in VBA.",
                fg=C_WARNING,
            )
            self.btn_assign.config(state="normal")
        else:
            self.lbl_sig_hint.config(
                text=f"✕ Incompatible: {plan.reason}",
                fg=C_DANGER,
            )
            self.btn_assign.config(state="disabled")

    def _on_assign(self) -> None:
        sel = self.lst_subs.curselection()
        if not sel or not self._current_procs or sel[0] >= len(self._current_procs):
            return
        proc, plan = self._current_procs[sel[0]]
        mod_name = self.cbo_module.get()
        mod = self._module_map.get(mod_name)
        if not mod:
            return
        self.destroy()
        self.studio.on_assign_vba_proc(self.node, proc, mod, plan)


class SmartMacroFlyout(tk.Toplevel):
    """
    Inline Smart Macro Linker flyout positioned right beside the clicked tree control.
    Features:
    - Control context header (Name, ID, Type, Current Macro).
    - Instant live search bar filtering across all VBA modules in real time.
    - Status-coded procedure list with 16px/24px vector icons from UIIconVault.
    - 1-step automatic VBA signature updater & assigner.
    - Fast unlink action.
    - Spacious doubled dimensions (780x520) with resizable support.
    """

    def __init__(self, master, item_id: str, node: RibbonNode):
        super().__init__(master)
        self.studio = master
        self.item_id = item_id
        self.node = node
        self.title("Smart Macro Linker")
        self.configure(bg=C_BG_WINDOW)
        self.transient(master)
        self.resizable(True, True)
        self.minsize(640, 420)

        self._attr_key = macro_attr_key(node.node_type)
        self._cur_macro = node.attributes.get(self._attr_key, "").strip()
        self._flyout_width = 780
        self._flyout_height = 520
        self._all_procedures: list[tuple[VbaProcedureInfo, VbaModuleInfo, VbaSignatureUpdatePlan]] = []
        self._filtered: list[tuple[VbaProcedureInfo, VbaModuleInfo, VbaSignatureUpdatePlan]] = []
        self._iid_to_proc: dict[str, tuple[VbaProcedureInfo, VbaModuleInfo, VbaSignatureUpdatePlan]] = {}

        # System standard vector icons (16px default, 24px available)
        self._icons = UIIconVault.get_photos(16)
        self._icons_24 = UIIconVault.get_photos(24)

        card = tk.Frame(
            self, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1, padx=16, pady=14
        )
        card.pack(fill="both", expand=True, padx=10, pady=10)

        # 1. Header Frame
        hdr = tk.Frame(card, bg=C_BG_CARD)
        hdr.pack(fill="x", pady=(0, 6))

        title_txt = f"Link Macro: {node.label or node.node_id}"
        tk.Label(
            hdr,
            text=title_txt,
            font=("Segoe UI", 11, "bold"),
            bg=C_BG_CARD,
            fg=C_TEXT_PRIMARY,
            anchor="w",
        ).pack(side="left")

        # Sub-header info
        info_txt = f"ID: {node.node_id}   •   Control: {node_title(node.node_type)}   •   Attribute: {self._attr_key}"
        if self._cur_macro:
            info_txt += f"   •   Currently Assigned: {self._cur_macro}"
        tk.Label(
            card, text=info_txt, font=("Segoe UI", 9), bg=C_BG_CARD, fg=C_TEXT_MUTED, anchor="w"
        ).pack(fill="x", pady=(0, 10))

        # 2. Search Box (Instant Live Filter)
        search_frame = tk.Frame(card, bg=C_BG_CARD)
        search_frame.pack(fill="x", pady=(0, 8))

        tk.Label(
            search_frame, text="🔍", font=("Segoe UI", 10), bg=C_BG_CARD, fg=C_TEXT_MUTED
        ).pack(side="left", padx=(0, 6))
        self.var_search = tk.StringVar()
        self.ent_search = tk.Entry(
            search_frame,
            textvariable=self.var_search,
            font=("Segoe UI", 10),
            bg="#f8fafc",
            fg=C_TEXT_PRIMARY,
            bd=1,
            relief="solid",
            highlightthickness=1,
            highlightcolor="#0ea5e9",
        )
        self.ent_search.pack(side="left", fill="x", expand=True, ipady=4)
        self.ent_search.bind("<KeyRelease>", lambda _e: self._filter_procedures())
        self.ent_search.bind("<Down>", lambda _e: self._focus_first_procedure())
        self.ent_search.bind("<Return>", lambda _e: self._on_assign_selected())

        # 3. Procedure Table Container (ttk.Treeview with 16px/24px icons and columns)
        table_container = tk.Frame(card, bg=C_BG_CARD, highlightbackground=C_BORDER, highlightthickness=1)
        table_container.pack(fill="both", expand=True, pady=(0, 8))

        style = ttk.Style(self)
        style.configure(
            "FlyoutTree.Treeview",
            background=C_BG_CARD,
            fieldbackground=C_BG_CARD,
            foreground=C_TEXT_PRIMARY,
            font=("Segoe UI", 9),
            rowheight=26,
            bd=0,
        )
        style.configure(
            "FlyoutTree.Treeview.Heading",
            font=("Segoe UI", 9, "bold"),
            background="#f1f5f9",
            foreground=C_TEXT_PRIMARY,
        )
        style.map(
            "FlyoutTree.Treeview",
            background=[("selected", C_SEL_BG)],
            foreground=[("selected", C_SEL_FG)],
        )

        self.scrollbar = ttk.Scrollbar(table_container, orient="vertical")
        self.tree_procs = ttk.Treeview(
            table_container,
            columns=("module", "signature", "status"),
            show="tree headings",
            selectmode="browse",
            style="FlyoutTree.Treeview",
            yscrollcommand=self.scrollbar.set,
        )
        self.scrollbar.config(command=self.tree_procs.yview)
        self.scrollbar.pack(side="right", fill="y")
        self.tree_procs.pack(side="left", fill="both", expand=True)

        self.tree_procs.heading("#0", text="Procedure (Sub Name)", anchor="w")
        self.tree_procs.heading("module", text="Module", anchor="w")
        self.tree_procs.heading("signature", text="VBA Signature Preview", anchor="w")
        self.tree_procs.heading("status", text="Status", anchor="center")

        self.tree_procs.column("#0", width=250, minwidth=180, stretch=True)
        self.tree_procs.column("module", width=120, minwidth=90, stretch=False)
        self.tree_procs.column("signature", width=240, minwidth=180, stretch=True)
        self.tree_procs.column("status", width=130, minwidth=110, stretch=False, anchor="center")

        self.tree_procs.tag_configure("assigned", font=("Segoe UI", 9, "bold"))
        self.tree_procs.tag_configure("compatible", font=("Segoe UI", 9))
        self.tree_procs.tag_configure("warning", font=("Segoe UI", 9))
        self.tree_procs.tag_configure("incompatible", font=("Segoe UI", 9), foreground="#94a3b8")

        self.tree_procs.bind("<<TreeviewSelect>>", self._on_proc_select)
        self.tree_procs.bind("<Double-Button-1>", lambda _e: self._on_assign_selected())
        self.tree_procs.bind("<Return>", lambda _e: self._on_assign_selected())

        # Backwards compatibility alias
        self.lst_procs = self.tree_procs

        # 4. Live Signature Status Card
        hint_card = tk.Frame(
            card, bg="#f8fafc", highlightbackground=C_BORDER, highlightthickness=1, padx=10, pady=8
        )
        hint_card.pack(fill="x", pady=(0, 10))

        self.lbl_hint = tk.Label(
            hint_card,
            text="Select a Sub to inspect callback signature compatibility.",
            font=("Segoe UI", 9),
            bg="#f8fafc",
            fg=C_TEXT_MUTED,
            anchor="w",
            justify="left",
        )
        self.lbl_hint.pack(fill="x")

        # 5. Action Toolbar (Bottom)
        btn_bar = tk.Frame(card, bg=C_BG_CARD)
        btn_bar.pack(fill="x", side="bottom")

        if self._cur_macro:
            btn_clear = tk.Button(
                btn_bar,
                text="Unlink Macro",
                font=("Segoe UI", 9),
                bd=0,
                bg=C_BG_CARD,
                fg=C_DANGER,
                cursor="hand2",
                command=self._on_clear_macro,
            )
            btn_clear.pack(side="left")

        self.lbl_count = tk.Label(
            btn_bar, text="", font=("Segoe UI", 8), bg=C_BG_CARD, fg=C_TEXT_MUTED
        )
        self.lbl_count.pack(side="left", padx=(12, 0))

        # Right CTA buttons
        self.btn_assign = create_studio_button(btn_bar, "Link Macro", self._on_assign_selected)
        self.btn_assign.pack(side="right")
        self.btn_assign.config(state="disabled")

        btn_cancel = create_studio_button(btn_bar, "Cancel", self.destroy)
        btn_cancel.pack(side="right", padx=(8, 0))

        self.bind("<Escape>", lambda _e: self.destroy())

        # Populate procedures from snapshot
        self._load_snapshot_procedures()

        # Position flyout centered / spacious
        self._position_flyout()

        self.ent_search.focus_set()

    def _focus_first_procedure(self) -> None:
        children = self.tree_procs.get_children()
        if children:
            self.tree_procs.focus_set()
            self.tree_procs.selection_set(children[0])
            self.tree_procs.focus(children[0])

    def _load_snapshot_procedures(self) -> None:
        snap = self.studio._get_cached_vba_snapshot_for_active_file()
        self._all_procedures.clear()
        if snap is None or not snap.modules:
            self.tree_procs.insert(
                "",
                "end",
                image=self._icons["macro_pending"],
                text="VBA Subs not loaded from file",
                values=("", "", "Use Tools > Macro Manager"),
            )
            self.lbl_hint.config(
                text="VBA project not scanned. Open Tools > Macro Manager... and click Scan VBA Project.",
                fg=C_TEXT_MUTED,
            )
            self.btn_assign.config(state="disabled")
            return

        for mod in snap.modules:
            if mod.module_type == 1:  # Standard modules
                for proc in mod.procedures:
                    if proc.kind == "Sub" and not proc.name.startswith("_"):
                        plan = plan_vba_signature_update(proc, self.node.node_type, mod.source_code)
                        self._all_procedures.append((proc, mod, plan))

        self._filter_procedures()

    def _filter_procedures(self) -> None:
        query = self.var_search.get().strip().lower()
        for iid in self.tree_procs.get_children():
            self.tree_procs.delete(iid)
        self._filtered.clear()
        self._iid_to_proc.clear()

        if not self._all_procedures:
            return

        match_iid = None
        for idx, (proc, mod, plan) in enumerate(self._all_procedures):
            full_name = f"{mod.name}.{proc.name}"
            if query and (query not in proc.name.lower() and query not in mod.name.lower()):
                continue

            self._filtered.append((proc, mod, plan))
            is_assigned = (
                self._cur_macro.lower() == proc.name.lower()
                or self._cur_macro.lower() == full_name.lower()
            )

            if is_assigned:
                ico = self._icons["macro_ok"]
                status_txt = "Currently Assigned"
                tag = "assigned"
            elif plan.already_compatible:
                ico = self._icons["macro_link"]
                status_txt = "Compatible"
                tag = "compatible"
            elif plan.can_update:
                ico = self._icons["macro_warn"]
                status_txt = "Needs Update"
                tag = "warning"
            else:
                ico = self._icons["macro_err"]
                status_txt = "Incompatible"
                tag = "incompatible"

            iid = f"sub_{len(self._filtered)}"
            self.tree_procs.insert(
                "",
                "end",
                iid=iid,
                image=ico,
                text=proc.name,
                values=(mod.name, proc.params or "(no parameters)", status_txt),
                tags=(tag,),
            )
            self._iid_to_proc[iid] = (proc, mod, plan)

            if is_assigned and match_iid is None:
                match_iid = iid

        total_cnt = len(self._all_procedures)
        filt_cnt = len(self._filtered)
        self.lbl_count.config(text=f"Showing {filt_cnt} of {total_cnt} procedure(s)")

        children = self.tree_procs.get_children()
        if children:
            sel_target = match_iid if match_iid in children else children[0]
            self.tree_procs.selection_set(sel_target)
            self.tree_procs.focus(sel_target)
            self.tree_procs.see(sel_target)
            self._on_proc_select()
        else:
            self.tree_procs.insert(
                "",
                "end",
                text="No matching Subs found...",
                values=("", "", "Try different keywords"),
            )
            self.btn_assign.config(state="disabled")
            self.lbl_hint.config(
                text="No matching procedures found in standard VBA modules. Try a different search term.",
                fg=C_TEXT_MUTED,
            )

    def _get_selected_proc_item(self) -> tuple[VbaProcedureInfo, VbaModuleInfo, VbaSignatureUpdatePlan] | None:
        sel = self.tree_procs.selection()
        if not sel:
            return None
        return self._iid_to_proc.get(sel[0])

    def _on_proc_select(self, _event=None) -> None:
        item = self._get_selected_proc_item()
        if not item:
            self.btn_assign.config(state="disabled")
            return
        proc, mod, plan = item
        full_name = f"{mod.name}.{proc.name}"
        is_assigned = (
            self._cur_macro.lower() == proc.name.lower()
            or self._cur_macro.lower() == full_name.lower()
        )
        if is_assigned:
            self.lbl_hint.config(
                text=f"✔ Currently Assigned: Sub {proc.name}({proc.params or ''}) in {mod.name}",
                fg=C_SUCCESS,
            )
            self.btn_assign.config(state="normal")
        elif plan.already_compatible:
            self.lbl_hint.config(
                text=f"✓ Signature is compatible: Sub {proc.name}({proc.params or ''}) in {mod.name}",
                fg=C_SUCCESS,
            )
            self.btn_assign.config(state="normal")
        elif plan.can_update:
            self.lbl_hint.config(
                text=f"⚠ Declaration needs Ribbon parameters. Clicking 'Link Macro' will update Sub {proc.name} in VBA automatically.",
                fg=C_WARNING,
            )
            self.btn_assign.config(state="normal")
        else:
            self.lbl_hint.config(
                text=f"✕ Incompatible: {plan.reason}",
                fg=C_DANGER,
            )
            self.btn_assign.config(state="disabled")

    def _on_assign_selected(self) -> None:
        item = self._get_selected_proc_item()
        if not item:
            return
        proc, mod, plan = item
        self.destroy()
        self.studio.on_assign_vba_proc(self.node, proc, mod, plan)

    def _on_clear_macro(self) -> None:
        self.destroy()
        self.studio.on_ctx_clear_macro()

    def _position_flyout(self) -> None:
        self.update_idletasks()
        w, h = getattr(self, "_flyout_width", 780), getattr(self, "_flyout_height", 520)
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()

        master_x = self.studio.winfo_rootx()
        master_y = self.studio.winfo_rooty()
        master_w = self.studio.winfo_width()
        master_h = self.studio.winfo_height()

        tx = master_x + (master_w - w) // 2
        ty = master_y + (master_h - h) // 2

        tx = max(10, min(tx, sw - w - 20))
        ty = max(10, min(ty, sh - h - 40))

        self.geometry(f"{w}x{h}+{tx}+{ty}")
        self.grab_set()



