"""
Right-click context menu builder for the Ribbon Hierarchy Treeview explorer.
"""

import tkinter as tk

from ..config import C_BG_CARD, C_TEXT_PRIMARY, C_TREE_SEL_BG, C_TREE_SEL_FG
from ..constants import POPULAR_ICONS
from ..models import MACRO_CONTROL_TYPES, macro_attr_key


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
    tree.selection_set(item_id)
    tree.focus(item_id)
    tree.see(item_id)
    tree.focus_set()
    # Rows that are not controls (file, preserved blocks) must not keep acting on the
    # previously selected control; control rows get their node right away.
    studio.selected_node = studio._node_map.get(item_id)
    studio._update_action_glyphs()
    tree.update_idletasks()


def _add_position_menu(menu, studio, node, caption: str, targets, end_label: str) -> None:
    """`caption ▸ After ▸ … | Before ▸ … | <end_label>` for insertAfterMso / insertBeforeMso."""
    cur_after = node.attributes.get("insertAfterMso", "")
    cur_before = node.attributes.get("insertBeforeMso", "")
    pos_menu = _make_menu(menu)
    for attr, word, current, icon in (
        ("insertAfterMso", "After", cur_after, "insert_after"),
        ("insertBeforeMso", "Before", cur_before, "insert_before"),
    ):
        sub = _make_menu(pos_menu)
        for target_id, target_label in targets:
            sub.add_command(
                label=f"{target_label}  ({target_id})",
                image=studio.ui_icons["radio_on" if current == target_id else "radio_off"],
                compound="left",
                command=lambda a=attr, t=target_id: studio.on_ctx_set_position(a, t),
            )
        if targets:
            sub.add_separator()
        other = bool(current) and current not in {t for t, _l in targets}
        sub.add_command(
            label=f"Other ({current})..." if other else "Other built-in ID...",
            image=studio.ui_icons["radio_on" if other else "radio_off"],
            compound="left",
            command=lambda a=attr: studio.on_ctx_set_position_custom(a),
        )
        pos_menu.add_cascade(
            label=word, image=studio.ui_icons[icon], compound="left", menu=sub
        )
    pos_menu.add_separator()
    pos_menu.add_command(
        label=end_label,
        image=studio.ui_icons["radio_off" if (cur_after or cur_before) else "radio_on"],
        compound="left",
        command=studio.on_ctx_clear_position,
    )
    menu.add_cascade(
        label=caption, image=studio.ui_icons["position"], compound="left", menu=pos_menu
    )


def show_tree_context_menu(studio, event) -> None:
    """Build and pop up the context-aware menu for the clicked Treeview node."""
    dropdown_menu = getattr(studio, "_flat_dropdown_menu", None)
    if dropdown_menu is not None:
        dropdown_menu.close()
    studio._clear_tree_hover()
    item_id = studio.tree.identify_row(event.y)
    if not item_id:
        return

    tags = studio.tree.item(item_id, "tags")
    _select_row_for_menu(studio, studio._doc_root_item if "hint" in tags else item_id)
    if "document" in tags or "hint" in tags:
        studio.hover_tooltip.hide()
        has_doc = studio.work_copy is not None
        doc_state = "normal" if has_doc else "disabled"
        menu = _make_menu(studio.tree, relief="flat")
        studio._active_ctx_menu = menu
        menu.add_command(
            label="Open...", image=studio.ui_icons["open_file"], compound="left",
            command=studio.on_open_file,
        )
        menu.add_separator()
        menu.add_command(
            label="Save", image=studio.ui_icons["save"], compound="left", accelerator="Ctrl+S",
            state="normal" if has_doc else "disabled", command=studio.on_save,
        )
        menu.add_command(
            label="Save As...", image=studio.ui_icons["save"], compound="left", accelerator="Ctrl+Shift+S",
            state="normal" if has_doc else "disabled", command=studio.on_save_as,
        )
        menu.add_separator()
        menu.add_command(
            label="New Custom Tab...", image=studio.ui_icons["add_tab"], compound="left",
            state=doc_state, command=studio.on_add_tab,
        )
        menu.add_command(
            label="New Group in Built-in Tab...", image=studio.ui_icons["tab_builtin"],
            compound="left", state=doc_state, command=studio.on_add_builtin_group,
        )
        menu.add_separator()
        menu.add_command(
            label="Manage Icons...", image=studio.ui_icons["image"], compound="left",
            state=doc_state, command=studio.on_open_custom_icons,
        )
        menu.add_separator()
        menu.add_command(
            label="Remove Custom UI...", image=studio.ui_icons["clean_ui"], compound="left",
            state=doc_state, command=studio.on_remove_custom_ui,
        )
        menu.tk_popup(event.x_root, event.y_root)
        return

    if "preserved" in tags:
        studio.hover_tooltip.hide()
        menu = _make_menu(studio.tree, relief="flat")
        studio._active_ctx_menu = menu
        menu.add_command(
            label="View / Edit in XML Editor",
            image=studio.ui_icons["jump_xml"],
            compound="left",
            command=studio.txt_xml.focus_set,  # the block is already highlighted there
        )
        menu.tk_popup(event.x_root, event.y_root)
        return

    node = studio._node_map.get(item_id)
    if not node:
        return

    studio.hover_tooltip.hide()
    # Built-in / qualified nodes are identified by idMso / idQ, not by an editable `id`.
    id_state = "disabled" if ("idMso" in node.attributes or "idQ" in node.attributes) else "normal"

    menu = _make_menu(studio.tree, relief="flat")
    studio._active_ctx_menu = menu
    builtin_tab = node.node_type == "tab" and "idMso" in node.attributes

    if node.node_type not in ("separator", "menuSeparator") and not builtin_tab:
        menu.add_command(
            label="Rename Label...",
            image=studio.ui_icons["rename"],
            compound="left",
            accelerator="F2",
            command=studio.on_ctx_rename,
        )

    if node.node_type in MACRO_CONTROL_TYPES:
        attr_key = macro_attr_key(node.node_type)
        cur_macro = node.attributes.get(attr_key, "").strip()
        if cur_macro:
            macro_label = f"Macro: {cur_macro}"
        elif attr_key == "onChange":
            macro_label = "onChange Macro"
        else:
            macro_label = "Macro Callback"
        macro_menu = _make_menu(menu)
        macro_menu.add_command(
            label="Assign from VBA...",
            image=studio.ui_icons["vba_scan"],
            compound="left",
            command=studio.on_ctx_open_macro_manager,
        )
        macro_menu.add_command(
            label="Enter Macro Name...",
            image=studio.ui_icons["rename"],
            compound="left",
            command=studio.on_ctx_enter_macro,
        )
        macro_menu.add_separator()
        macro_menu.add_command(
            label=f"Clear Macro ({cur_macro})" if cur_macro else "Clear Macro",
            image=studio.ui_icons["clear"],
            compound="left",
            state="normal" if cur_macro else "disabled",
            command=studio.on_ctx_clear_macro,
        )
        menu.add_cascade(
            label=macro_label,
            image=studio.ui_icons["macro"],
            compound="left",
            menu=macro_menu,
        )

        if node.node_type == "dropDown":
            menu.add_command(
                label="Manage Dropdown Items...",
                image=studio.ui_icons["manage_items"],
                compound="left",
                command=studio.on_ctx_manage_items,
            )

        menu.add_separator()

        icon_menu = _make_menu(menu)
        cur_mso = node.attributes.get("imageMso", "")
        cur_img = node.attributes.get("image", "")
        mso_menu = _make_menu(icon_menu)
        for ico in POPULAR_ICONS:
            mso_menu.add_command(
                label=ico,
                image=studio.ui_icons["tick" if cur_mso == ico else "star"],
                compound="left",
                command=lambda i=ico: studio.on_ctx_set_icon_mso(i),
            )
        mso_menu.add_separator()
        mso_menu.add_command(
            label="Browse All 200+ Preset Icons...",
            image=studio.ui_icons["search"],
            compound="left",
            command=studio.on_ctx_open_icon_picker,
        )
        icon_menu.add_cascade(
            label="Built-in Office Icons (imageMso)",
            image=studio.ui_icons["star"],
            compound="left",
            menu=mso_menu,
        )
        icon_menu.add_command(
            label="Enter imageMso Name...",
            image=studio.ui_icons["id"],
            compound="left",
            command=studio.on_ctx_enter_icon_mso,
        )

        custom_menu = _make_menu(icon_menu)
        if studio.custom_icons:
            for c_id in sorted(studio.custom_icons.keys()):
                custom_menu.add_command(
                    label=c_id,
                    image=studio.ui_icons["tick" if cur_img == c_id else "image"],
                    compound="left",
                    command=lambda i=c_id: studio.on_ctx_set_custom_image(i),
                )
            custom_menu.add_separator()
        custom_menu.add_command(
            label="Manage Icons...",
            image=studio.ui_icons["image"],
            compound="left",
            command=studio.on_open_custom_icons,
        )
        icon_menu.add_cascade(
            label="Custom PNG Icons",
            image=studio.ui_icons["image"],
            compound="left",
            menu=custom_menu,
        )

        if node.node_type in ("button", "menu", "splitButton"):
            icon_menu.add_separator()
            cur_size = node.attributes.get("size", "normal").lower()
            icon_menu.add_command(
                label="Large (Big Icon)",
                image=studio.ui_icons["radio_on" if cur_size == "large" else "radio_off"],
                compound="left",
                command=lambda: studio.on_ctx_set_size("large"),
            )
            icon_menu.add_command(
                label="Normal (Small Icon)",
                image=studio.ui_icons["radio_on" if cur_size == "normal" else "radio_off"],
                compound="left",
                command=lambda: studio.on_ctx_set_size("normal"),
            )

        icon_menu.add_separator()
        icon_menu.add_command(
            label="Remove Icon",
            image=studio.ui_icons["clear"],
            compound="left",
            command=studio.on_ctx_remove_icon,
        )
        menu.add_cascade(
            label="Change Icon", image=studio.ui_icons["image"], compound="left", menu=icon_menu
        )

        if node.node_type in ("button", "menu", "splitButton"):
            disp_menu = _make_menu(menu)
            sl = node.attributes.get("showLabel", "true") == "true"
            si = node.attributes.get("showImage", "true") == "true"
            disp_menu.add_command(
                label="Show Label",
                image=studio.ui_icons["check_on" if sl else "check_off"],
                compound="left",
                command=studio.on_ctx_toggle_show_label,
            )
            disp_menu.add_command(
                label="Show Icon",
                image=studio.ui_icons["check_on" if si else "check_off"],
                compound="left",
                command=studio.on_ctx_toggle_show_icon,
            )
            menu.add_cascade(
                label="Display Options",
                image=studio.ui_icons["eye"],
                compound="left",
                menu=disp_menu,
            )

        menu.add_command(
            label="Edit Supertip (Tooltip)...",
            image=studio.ui_icons["supertip"],
            compound="left",
            command=studio.on_ctx_set_tooltip,
        )
        menu.add_command(
            label="Change XML ID...",
            image=studio.ui_icons["id"],
            compound="left",
            state=id_state,
            command=studio.on_ctx_change_id,
        )
        menu.add_separator()

    elif node.node_type == "tab":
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
            _add_position_menu(
                menu, studio, node, "Position",
                [(tab_id, label) for tab_id, label, _g in studio.builtin_tabs()],
                "End of the Ribbon",
            )
            menu.add_command(
                label="Change Tab ID...",
                image=studio.ui_icons["id"],
                compound="left",
                state=id_state,
                command=studio.on_ctx_change_id,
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
        parent = node.parent
        if parent is not None and parent.node_type == "tab" and "idMso" in parent.attributes:
            _add_position_menu(
                menu, studio, node, "Position in Tab", studio.builtin_groups_of(parent),
                "End of the tab",
            )
        menu.add_command(
            label="Change Group ID...",
            image=studio.ui_icons["id"],
            compound="left",
            state=id_state,
            command=studio.on_ctx_change_id,
        )
        menu.add_separator()

    studio._active_ctx_menu = menu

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
        label="Jump to Line in XML Editor",
        image=studio.ui_icons["jump_xml"],
        compound="left",
        command=studio.on_ctx_jump_to_xml,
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


def show_macro_actions_menu(studio, item_id: str, node, x_root: int, y_root: int) -> None:
    """
    Dedicated Macro actions menu for control rows (opened via ⋯ button or macro action).
    Offers Smart Macro Linker, Generate Callback Stub, Enter Macro Name, and Clear Macro.
    """
    dropdown_menu = getattr(studio, "_flat_dropdown_menu", None)
    if dropdown_menu is not None:
        dropdown_menu.close()
    studio._clear_tree_hover()
    _select_row_for_menu(studio, item_id)
    studio.hover_tooltip.hide()

    attr_key = macro_attr_key(node.node_type)
    cur_macro = node.attributes.get(attr_key, "").strip()

    menu = _make_menu(studio.tree, relief="flat")
    studio._active_ctx_menu = menu
    studio._active_ctx_menu = menu

    # 1. Smart Macro Linker (Primary action)
    icon_key = studio._macro_icon_for(node)
    linker_icon = (
        studio.tree_icons.get(icon_key)
        or studio.tree_icons.get("macro_link")
        or studio.ui_icons.get("vba_scan")
    )
    menu.add_command(
        label="Smart Macro Linker...",
        image=linker_icon,
        compound="left",
        font=("Segoe UI", 10, "bold"),
        command=lambda: studio._open_smart_macro_flyout(item_id, node),
    )

    # 2. Generate Callback Stub...
    menu.add_command(
        label="Generate Callback Stub...",
        image=studio.ui_icons.get("copy"),
        compound="left",
        command=lambda: studio.on_generate_callback_stub(node),
    )

    # 3. Enter Macro Name...
    menu.add_command(
        label="Enter Macro Name...",
        image=studio.ui_icons.get("rename"),
        compound="left",
        command=studio.on_ctx_enter_macro,
    )

    # 4. Clear Macro (if assigned)
    if cur_macro:
        menu.add_separator()
        menu.add_command(
            label=f"Clear Macro ({cur_macro})",
            image=studio.ui_icons.get("clear"),
            compound="left",
            command=studio.on_ctx_clear_macro,
        )

    menu.tk_popup(x_root, y_root)
