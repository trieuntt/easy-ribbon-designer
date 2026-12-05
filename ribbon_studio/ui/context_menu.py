"""
Right-click context menu builder for the Ribbon Hierarchy Treeview explorer.
Property editing lives in the Properties Inspector; this menu stays minimal with
structural and navigation actions only.
"""

import tkinter as tk

from ..config import C_BG_CARD, C_TEXT_PRIMARY, C_TREE_SEL_BG, C_TREE_SEL_FG
from .tooltip import hide_active_tooltip


def _make_menu(parent, relief: str | None = None) -> tk.Menu:
    opts = {
        "tearoff": False,
        "bg": C_BG_CARD,
        "fg": C_TEXT_PRIMARY,
        "font": ("Segoe UI", 10),
        "activebackground": C_TREE_SEL_BG,
        "activeforeground": C_TREE_SEL_FG,
        "bd": 1,
    }
    if relief:
        opts["relief"] = relief
    return tk.Menu(parent, **opts)


def _select_row_for_menu(studio, item_id: str) -> None:
    """
    Make the row a menu acts on visibly selected and focused BEFORE the menu opens
    (right-click, ⋯ or Shift+F10). The popup runs a modal loop on Windows, so the
    selection is redrawn now instead of after the menu closes.
    """
    tree = studio.tree
    if tree.selection() != (item_id,):
        tree.selection_set(item_id)
    if tree.focus() != item_id:
        tree.focus(item_id)
    tree.see(item_id)
    tree.focus_set()
    # Rows that are not controls (file, preserved blocks) must not keep acting on the
    # previously selected control; control rows get their node right away.
    if hasattr(studio, "_flush_inspector_edits"):
        studio._flush_inspector_edits()
    tags = tree.item(item_id, "tags")
    studio.selected_node = studio._node_map.get(item_id)
    if hasattr(studio, "_update_action_glyphs"):
        studio._update_action_glyphs()
    if hasattr(studio, "properties_inspector"):
        if studio.selected_node is not None:
            studio.properties_inspector.refresh()
        elif "file" in tags:
            studio.properties_inspector.set_file_selected(True)
        elif "document" in tags:
            studio.properties_inspector.set_document_selected(True)
        elif "preserved" in tags:
            block = next((t.split(":", 1)[1] for t in tags if t.startswith("preserved:")), "preserved")
            studio.properties_inspector.set_preserved_block(block)
        else:
            studio.properties_inspector.clear_selection()
    tree.update_idletasks()


def show_document_context_menu(studio, x_root: int, y_root: int) -> None:
    """Build and pop up the Document context menu (from tree root or top-left document header)."""
    hide_active_tooltip(studio)
    has_doc = studio.work_copy is not None
    doc_state = "normal" if has_doc else "disabled"
    menu = _make_menu(studio.tree, relief="flat")
    studio._active_ctx_menu = menu
    menu.add_command(
        label="Open...",
        image=studio.ui_icons["open_file"],
        compound="left",
        command=studio.on_open_file,
    )
    menu.add_separator()
    menu.add_command(
        label="Save",
        image=studio.ui_icons["save"],
        compound="left",
        accelerator="Ctrl+S",
        state="normal" if has_doc else "disabled",
        command=studio.on_save,
    )
    menu.add_command(
        label="Save As...",
        image=studio.ui_icons["save"],
        compound="left",
        accelerator="Ctrl+Shift+S",
        state="normal" if has_doc else "disabled",
        command=studio.on_save_as,
    )
    if hasattr(studio, "on_test_in_office"):
        menu.add_command(
            label="Test in Office",
            image=studio.ui_icons["vba_scan"],
            compound="left",
            accelerator="F9",
            state="normal" if has_doc else "disabled",
            command=studio.on_test_in_office,
        )
    menu.add_separator()
    menu.add_command(
        label="New Custom Tab...",
        image=studio.ui_icons["add_tab"],
        compound="left",
        state=doc_state,
        command=studio.on_add_tab,
    )
    menu.add_command(
        label="New Group in Built-in Tab...",
        image=studio.ui_icons["tab_builtin"],
        compound="left",
        state=doc_state,
        command=studio.on_add_builtin_group,
    )
    doc_row = getattr(studio, "_doc_row_id", "")
    has_expandable = any(
        studio.tree.get_children(iid)
        for iid in (
            studio.tree.get_children(doc_row)
            if doc_row and studio.tree.exists(doc_row)
            else studio.tree.get_children("")
        )
        if "hint" not in studio.tree.item(iid, "tags")
    )
    tree_state = "normal" if has_expandable else "disabled"
    if hasattr(studio, "on_expand_all"):
        menu.add_separator()
        menu.add_command(
            label="Expand All",
            image=studio.ui_icons["expand_all"],
            compound="left",
            state=tree_state,
            command=studio.on_expand_all,
        )
        menu.add_command(
            label="Collapse All",
            image=studio.ui_icons["collapse_all"],
            compound="left",
            state=tree_state,
            command=studio.on_collapse_all,
        )
    menu.add_separator()
    menu.add_command(
        label="Manage Icons...",
        image=studio.ui_icons["image"],
        compound="left",
        state=doc_state,
        command=studio.on_open_custom_icons,
    )
    menu.add_separator()
    menu.add_command(
        label="Remove Custom UI...",
        image=studio.ui_icons["delete"],
        compound="left",
        state=doc_state,
        command=studio.on_remove_custom_ui,
    )
    menu.tk_popup(x_root, y_root)


def show_tree_context_menu(studio, event) -> None:
    """Build and pop up the context-aware menu for the clicked Treeview node."""
    dropdown_menu = getattr(studio, "_flat_dropdown_menu", None)
    if dropdown_menu is not None:
        dropdown_menu.close()
    if hasattr(studio, "_clear_tree_hover"):
        studio._clear_tree_hover()
    item_id = studio.tree.identify_row(event.y)
    if not item_id:
        studio.tree.selection_set(())
        studio.tree.focus("")
        studio.tree.focus_set()
        studio.selected_node = None
        if hasattr(studio, "_update_action_glyphs"):
            studio._update_action_glyphs()
        if hasattr(studio, "properties_inspector"):
            studio.properties_inspector.set_preserved_block(None)
        show_document_context_menu(studio, event.x_root, event.y_root)
        return

    tags = studio.tree.item(item_id, "tags")
    if "document" in tags or "file" in tags:
        _select_row_for_menu(studio, item_id)
        show_document_context_menu(studio, event.x_root, event.y_root)
        return
    if "hint" in tags:
        doc_row = getattr(studio, "_doc_row_id", "")
        if doc_row and studio.tree.exists(doc_row):
            _select_row_for_menu(studio, doc_row)
        else:
            studio.tree.selection_set(())
            studio.tree.focus("")
            studio.tree.focus_set()
            studio.selected_node = None
            if hasattr(studio, "_update_action_glyphs"):
                studio._update_action_glyphs()
            if hasattr(studio, "properties_inspector"):
                studio.properties_inspector.set_preserved_block(None)
        show_document_context_menu(studio, event.x_root, event.y_root)
        return
    _select_row_for_menu(studio, item_id)

    if "preserved" in tags:
        hide_active_tooltip(studio)
        menu = _make_menu(studio.tree, relief="flat")
        studio._active_ctx_menu = menu
        if hasattr(studio, "on_export_xml_file"):
            menu.add_command(
                label="Export XML File...",
                image=studio.ui_icons["save"],
                compound="left",
                command=studio.on_export_xml_file,
            )
        menu.tk_popup(event.x_root, event.y_root)
        return

    node = studio._node_map.get(item_id)
    if not node:
        return

    hide_active_tooltip(studio)

    menu = _make_menu(studio.tree, relief="flat")
    studio._active_ctx_menu = menu
    builtin_tab = node.node_type == "tab" and "idMso" in node.attributes

    if node.node_type == "tab":
        menu.add_command(
            label="Add Group inside Tab",
            image=studio.ui_icons["add_group"],
            compound="left",
            command=studio.on_add_group,
        )
        if not builtin_tab:
            menu.add_command(
                label="New Custom Tab (after this one)...",
                image=studio.ui_icons["add_tab"],
                compound="left",
                command=lambda: studio.on_add_tab(after=node),
            )
        menu.add_separator()

    elif node.node_type == "group":
        add_menu = _make_menu(menu)
        add_menu.add_command(
            label="Button...", image=studio.ui_icons["button"], compound="left", command=studio.on_add_button
        )
        add_menu.add_command(
            label="DropDown...",
            image=studio.ui_icons["dropdown"],
            compound="left",
            command=studio.on_add_dropdown,
        )
        add_menu.add_command(
            label="EditBox...",
            image=studio.ui_icons["editbox"],
            compound="left",
            command=studio.on_add_editbox,
        )
        add_menu.add_command(
            label="Separator",
            image=studio.ui_icons["separator"],
            compound="left",
            command=studio.on_add_separator,
        )
        add_menu.add_command(
            label="Menu...",
            image=studio.ui_icons["menu"],
            compound="left",
            command=studio.on_add_menu,
        )
        add_menu.add_command(
            label="CheckBox...",
            image=studio.ui_icons["checkbox"],
            compound="left",
            command=lambda: studio.on_add_special_control("checkBox"),
        )
        add_menu.add_command(
            label="ToggleButton...",
            image=studio.ui_icons["togglebutton"],
            compound="left",
            command=lambda: studio.on_add_special_control("toggleButton"),
        )
        menu.add_cascade(
            label="Insert Control",
            image=studio.ui_icons["add_button"],
            compound="left",
            menu=add_menu,
        )
        menu.add_separator()

    if hasattr(studio, "on_duplicate_node"):
        menu.add_command(
            label="Duplicate",
            image=studio.ui_icons["copy"],
            compound="left",
            accelerator="Ctrl+D",
            state="disabled" if builtin_tab else "normal",
            command=studio.on_duplicate_node,
        )
        menu.add_command(
            label="Copy Node",
            image=studio.ui_icons["copy"],
            compound="left",
            accelerator="Ctrl+C",
            command=studio.on_copy_node,
        )
        has_clip = getattr(studio, "_clipboard_node", None) is not None
        menu.add_command(
            label="Paste Node",
            image=studio.ui_icons["insert_after"],
            compound="left",
            accelerator="Ctrl+V",
            state="normal" if has_clip else "disabled",
            command=studio.on_paste_node,
        )
        menu.add_separator()

    menu.add_command(
        label="Move Up",
        image=studio.ui_icons["move_up"],
        compound="left",
        accelerator="Alt+Up",
        command=studio.on_move_up,
    )
    menu.add_command(
        label="Move Down",
        image=studio.ui_icons["move_down"],
        compound="left",
        accelerator="Alt+Down",
        command=studio.on_move_down,
    )
    menu.add_separator()
    menu.add_command(
        label="Remove from Design" if builtin_tab else "Delete",
        image=studio.ui_icons["delete"],
        compound="left",
        accelerator="Del",
        command=studio.on_ctx_delete,
    )

    menu.tk_popup(event.x_root, event.y_root)
