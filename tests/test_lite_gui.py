import gc
import os
import tempfile
import tkinter as tk
from tkinter import ttk
import unittest
from unittest.mock import patch
import zipfile

from easy_ribbon_designer.constants import OFFICE_2007_NS, OFFICE_2010_NS
from easy_ribbon_designer.core import model_to_xml, read_office_package, xml_to_model
from easy_ribbon_designer.models import RibbonNode
from easy_ribbon_designer.ui import EasyRibbonDesigner


def _png_bytes(image: tk.PhotoImage) -> bytes:
    """Use Tk directly because Python 3.12 lacks PhotoImage.data()."""
    return image.tk.call(str(image), "data", "-format", "png")


def _make_dummy_xlsm(path: str) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
        zf.writestr("xl/workbook.xml", "<workbook/>")
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>",
        )


class TestLiteGuiEndToEnd(unittest.TestCase):
    def setUp(self) -> None:
        self.app = EasyRibbonDesigner()
        self.app.withdraw()
        self.app.update_idletasks()

    def tearDown(self) -> None:
        try:
            self.app.destroy()
        except Exception:
            pass

    def test_template_tree_columns_filter_undo_redo_and_save_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            xlsm = os.path.join(tmp, "sample.xlsm")
            _make_dummy_xlsm(xlsm)

            self.assertTrue(self.app.load_office_file(xlsm))
            self.assertFalse(self.app.is_dirty())
            self.assertEqual(self.app.detected_host, "excel")

            # Apply starter template
            self.app.on_apply_template("basic_medium")
            self.assertTrue(self.app.is_dirty())
            self.assertEqual(len(self.app.ribbon_model.children), 1)

            tab = self.app.ribbon_model.children[0]
            grp = tab.children[0]
            btn = grp.children[0]

            # Edit label, macro, and attach custom PNG
            self.app.apply_node_label(btn, "Export Report")
            self.app.apply_node_attr(btn, "onAction", "OnExportReport")
            png_bytes = b"\x89PNG\r\n\x1a\nFAKEPNG"
            self.app.attach_custom_png(btn, "ico_report", png_bytes)

            # Verify single-column Structure tree reflects updated label
            self.assertEqual(tuple(self.app.tree_pane.tree["columns"]), ())
            iid = self.app.tree_pane._node_to_iid[id(btn)]
            self.assertIn("Export Report", self.app.tree_pane.tree.item(iid, "text"))

            # Live filter narrows rows cleanly
            self.app.tree_pane.filter_var.set("OnExportReport")
            self.assertIn(id(btn), self.app.tree_pane._node_to_iid)
            self.app.tree_pane.filter_var.set("")

            # Reorder siblings & Undo/Redo
            second_btn = grp.children[1]
            self.app.reorder_sibling_node(second_btn, 0)
            self.assertIs(grp.children[0], second_btn)
            self.app.on_undo()
            self.assertEqual(self.app.ribbon_model.children[0].children[0].children[0].label, "Export Report")
            self.app.on_redo()
            self.assertEqual(self.app.ribbon_model.children[0].children[0].children[0].node_id, second_btn.node_id)

            # Save in-place creates .bak and writes verified OpenXML package
            self.assertTrue(self.app.on_save())
            self.assertFalse(self.app.is_dirty())
            self.assertTrue(os.path.isfile(f"{xlsm}.bak"))

            pkg = read_office_package(xlsm)
            self.assertIn("OnExportReport", pkg.xml_content)
            self.assertEqual(pkg.custom_images.get("ico_report"), png_bytes)

    def test_duplicate_copy_paste_and_delete(self) -> None:
        self.app.on_apply_template("basic_medium")
        grp = self.app.ribbon_model.children[0].children[0]
        initial_count = len(grp.children)
        first_btn = grp.children[0]

        self.app.selected_node = first_btn
        self.app.on_duplicate_node()
        self.assertEqual(len(grp.children), initial_count + 1)

        self.app.on_copy_node()
        self.assertTrue(self.app.has_clipboard())
        self.app.on_paste_node()
        self.assertEqual(len(grp.children), initial_count + 2)

        with patch("easy_ribbon_designer.ui.main_window.messagebox.askyesno", return_value=False) as mock_del:
            self.app.on_delete_node()
            mock_del.assert_called_once()
        self.assertEqual(len(grp.children), initial_count + 2)

        with patch("easy_ribbon_designer.ui.main_window.messagebox.askyesno", return_value=True) as mock_del:
            self.app.on_delete_node()
            mock_del.assert_called_once()
        self.assertEqual(len(grp.children), initial_count + 1)

    def _descendants(self, widget: tk.Misc) -> list[tk.Misc]:
        out: list[tk.Misc] = []
        for ch in widget.winfo_children():
            out.append(ch)
            out.extend(self._descendants(ch))
        return out

    def test_prop_pane_vars_survive_gc_and_schema_fields_match(self) -> None:
        self.app.on_apply_template("advanced_all")
        self.app.update_idletasks()
        tab = self.app.ribbon_model.children[0]
        grp_buttons = tab.children[0]
        btn = grp_buttons.children[0]
        split_btn = grp_buttons.children[2]
        dyn_menu = grp_buttons.children[4]
        menu_child_btn = grp_buttons.children[3].children[0]
        box_node = tab.children[2].children[2]

        # 1. Size Radiobutton StringVar survives garbage collection
        self.app.prop_pane.refresh(btn)
        gc.collect()
        rbs = [w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Radiobutton)]
        self.assertEqual(len(rbs), 2)
        var_name = str(rbs[0].cget("variable"))
        self.assertTrue(bool(self.app.tk.call("info", "exists", var_name)))
        self.assertEqual(self.app.getvar(var_name), "large")

        # 2. Built-in idMso readonly Entry StringVar survives GC and stays populated
        builtin_tab = RibbonNode("tab", "TabHome", "Home")
        builtin_tab.attributes["idMso"] = "TabHome"
        self.app.ribbon_model.add_child(builtin_tab)
        self.app.prop_pane.refresh(builtin_tab)
        gc.collect()
        entries = [w for w in self._descendants(self.app.prop_pane.form) if type(w) is ttk.Entry]
        self.assertTrue(entries)
        self.assertEqual(entries[0].get(), "TabHome")

        # 3. Schema-invalid fields are hidden on splitButton & menu child; boxStyle shown
        self.app.prop_pane.refresh(split_btn)
        lbls_split = {w.cget("text") for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Label)}
        self.assertNotIn("Label", lbls_split)
        self.assertNotIn("Icon (imageMso)", lbls_split)
        self.assertNotIn("Tooltip", lbls_split)

        self.app.prop_pane.refresh(menu_child_btn)
        lbls_menu_btn = {w.cget("text") for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Label)}
        self.assertNotIn("Size", lbls_menu_btn)

        self.app.prop_pane.refresh(box_node)
        lbls_box = {w.cget("text") for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Label)}
        self.assertIn("Box Style", lbls_box)
        self.assertNotIn("Label", lbls_box)

        self.app.prop_pane.refresh(dyn_menu)
        lbls_dyn = {w.cget("text") for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Label)}
        self.assertNotIn("Events", lbls_dyn)
        self.assertIn("ScreenTip", lbls_dyn)
        self.assertIn("KeyTip", lbls_dyn)
        self.assertIn("getContent", self.app.allowed_node_events(dyn_menu))

    def test_in_place_edit_preserves_widgets_and_tree_selection_on_flush(self) -> None:
        self.app.on_apply_template("basic_medium")
        grp = self.app.ribbon_model.children[0].children[0]
        btn1, btn2 = grp.children[0], grp.children[1]

        self.app._on_tree_select(btn1)
        entries = [w for w in self._descendants(self.app.prop_pane.form) if type(w) is ttk.Entry]
        label_entry = entries[0]
        label_var_name = str(label_entry.cget("textvariable"))
        self.app.setvar(label_var_name, "Updated Label")

        # Flushing via tree selection must update btn1 in-place WITHOUT destroying selection of btn2
        self.app._on_tree_select(btn2)
        self.assertEqual(btn1.label, "Updated Label")
        self.assertIs(self.app.selected_node, btn2)

        # Direct in-place edit must NOT destroy the currently mounted Entry widgets
        entries_b2 = [w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Entry)]
        ent_b2 = entries_b2[0]
        self.app.apply_node_label(btn2, "Export Updated")
        self.assertTrue(ent_b2.winfo_exists())

    def test_events_use_tree_editor_without_property_duplicate(self) -> None:
        self.app.on_apply_template("basic_medium")
        btn = self.app.ribbon_model.children[0].children[0].children[0]
        self.app._on_tree_select(btn)
        labels = [w.cget("text") for w in self._descendants(self.app.prop_pane.form)
                  if isinstance(w, ttk.Label)]
        self.assertNotIn("Events", labels)
        self.assertFalse(any(isinstance(w, ttk.Menubutton) for w in self._descendants(self.app.prop_pane.form)))

        self.app.tree_pane.insert_event_for_node(btn, "onAction")
        self.assertEqual(self.app.selected_event, (btn, "onAction"))
        self.app.vba_event_pane.on_unassign_macro()
        self.app._on_tree_select(btn)
        event_iid = self.app.tree_pane._event_to_iid[(id(btn), "onAction")]
        self.assertIn("unassigned", self.app.tree_pane.tree.item(event_iid, "text"))

    def test_insert_event_menu_uses_native_check_column(self) -> None:
        self.app.on_apply_template("basic_medium")
        button = self.app.ribbon_model.children[0].children[0].children[0]
        menu = tk.Menu(self.app.tree_pane, tearoff=False)
        self.assertTrue(self.app.tree_pane._populate_insert_event_menu(menu, button))

        action_index = next(i for i in range(menu.index("end") + 1)
                            if menu.entrycget(i, "label").startswith("onAction"))
        self.assertEqual(menu.type(action_index), "checkbutton")
        self.assertEqual(menu.entrycget(action_index, "label"), "onAction  (OnRefreshData)")
        action_var = menu.entrycget(action_index, "variable")
        self.assertTrue(self.app.getvar(action_var))
        menu.invoke(action_index)
        self.assertTrue(self.app.getvar(action_var))
        self.assertEqual(self.app.selected_event, (button, "onAction"))

        self.app.tree_pane.insert_event_for_node(button, "getEnabled")
        menu = tk.Menu(self.app.tree_pane, tearoff=False)
        self.app.tree_pane._populate_insert_event_menu(menu, button)
        enabled_index = next(i for i in range(menu.index("end") + 1)
                             if menu.entrycget(i, "label").startswith("getEnabled"))
        self.assertEqual(menu.type(enabled_index), "checkbutton")
        self.assertEqual(menu.entrycget(enabled_index, "label"), "getEnabled  (unassigned)")
        self.assertFalse(self.app.getvar(menu.entrycget(enabled_index, "variable")))

    @unittest.skipUnless(os.name == "nt", "Win32 menu handles")
    def test_native_dropdown_preserves_command_and_disabled_state(self) -> None:
        import ctypes
        from ctypes import wintypes as w
        from easy_ribbon_designer.ui.native_menu_icons import MenuInfo
        from easy_ribbon_designer.ui.native_popup import MenuItemInfo

        icons = self.app._menu_icons
        user = ctypes.WinDLL("user32")
        user.GetAncestor.argtypes = [w.HWND, w.UINT]
        user.GetAncestor.restype = w.HWND
        owner = user.GetAncestor(self.app.winfo_id(), 2)
        bar = icons.get_menu(owner)
        self.assertEqual(icons.bar.type(0), "cascade")
        self.assertEqual(icons.count(bar), icons.bar.index("end") + 1)
        handle = icons.submenu(bar, 0)
        get_item = user.GetMenuItemInfoW
        get_item.argtypes = [w.HMENU, w.UINT, w.BOOL, ctypes.POINTER(MenuItemInfo)]

        def save_info():
            info = MenuItemInfo(cbSize=ctypes.sizeof(MenuItemInfo), fMask=0x183)
            self.assertTrue(get_item(handle, 3, True, ctypes.byref(info)))
            return info

        import threading
        import time

        release = threading.Event()
        self.addCleanup(release.set)
        pane = self.app.vba_event_pane
        pane._run_com_task("Scanning VBA", lambda: release.wait(5), lambda _: None, quiet=True)
        before = save_info()
        # Enter the native menu loop, where Tk invokes its postcommands.
        post = user.PostMessageW
        post.argtypes = [w.HWND, w.UINT, ctypes.c_size_t, ctypes.c_ssize_t]

        def open_menu():
            post(owner, 0x112, 0xF100, 0)  # WM_SYSCOMMAND / SC_KEYMENU
            time.sleep(0.05)
            post(owner, 0x100, 40, 0)  # VK_DOWN
            time.sleep(0.15)
            post(owner, 0x1F, 0, 0)  # WM_CANCELMODE
            post(owner, 0x101, 27, 0)  # VK_ESCAPE

        self.app.deiconify()
        self.app.update()
        notifications = threading.Thread(target=open_menu, daemon=True)
        notifications.start()
        while notifications.is_alive():
            self.app.update()
        after = save_info()
        self.assertTrue(pane._busy)
        release.set()
        deadline = time.monotonic() + 3
        while pane._busy and time.monotonic() < deadline:
            self.app.update()
            time.sleep(0.01)
        self.assertFalse(pane._busy)
        style = MenuInfo(cbSize=ctypes.sizeof(MenuInfo), fMask=0x10)
        self.assertTrue(icons.get_info(handle, ctypes.byref(style)))
        self.assertTrue(style.dwStyle & 0x04000000)  # MNS_CHECKORBMP
        self.assertTrue(after.hbmpItem)
        self.assertFalse(after.fType & 0x100)  # MFT_OWNERDRAW
        self.assertTrue(after.fState & 3)
        self.assertEqual(after.wID, before.wID)

    def test_dropdown_and_context_menu_icons(self) -> None:
        from easy_ribbon_designer.ui.native_popup import _LAYERS

        menubar = self.app.nametowidget(self.app.cget("menu"))
        for name in ("File", "Edit", "Insert", "Tools"):
            self.assertEqual(menubar.entrycget(name, "image"), "")
            menu = menubar.nametowidget(menubar.entrycget(name, "menu"))
            if name == "Tools":
                self.assertNotIn("checkbutton", [menu.type(i) for i in range(menu.index("end") + 1)])
            for index in range(menu.index("end") + 1):
                if menu.type(index) in ("command", "cascade"):
                    self.assertIn(menu.icons[index], _LAYERS)

        self.app.on_apply_template("basic_medium")
        button = self.app.ribbon_model.children[0].children[0].children[0]
        iid = self.app.tree_pane._node_to_iid[id(button)]
        event = type("Event", (), {"x_root": 100, "y_root": 100, "y": 0})()
        with patch.object(self.app.tree_pane.tree, "identify_row", return_value=iid), \
             patch("easy_ribbon_designer.ui.tree_pane.Popup.show"):
            self.app.tree_pane._show_context_menu(event)
            self.app.tree_pane._open_more_menu()
        context_menu = self.app.tree_pane._ctx_menu
        for label, icon in (("Rename (F2)", "rename"), ("Delete (Del)", "delete"),
                            ("Copy (Ctrl+C)", "copy")):
            self.assertEqual(context_menu.icons[context_menu.index(label)], icon)

        if os.name == "nt":
            import ctypes
            from ctypes import wintypes as w
            from easy_ribbon_designer.ui.native_popup import MenuItemInfo, NativeMenu

            get_item = ctypes.WinDLL("user32").GetMenuItemInfoW
            get_item.argtypes = [w.HMENU, w.UINT, w.BOOL, ctypes.POINTER(MenuItemInfo)]
            for menu in (context_menu, self.app.tree_pane._more_menu):
                with NativeMenu(menu, None) as popup:
                    self.assertTrue(popup.bitmaps)
                    for index in range(menu.index("end") + 1):
                        if menu.type(index) == "separator":
                            continue
                        info = MenuItemInfo(cbSize=ctypes.sizeof(MenuItemInfo), fMask=0x80)
                        self.assertTrue(get_item(popup.handle, index, True, ctypes.byref(info)))
                        self.assertTrue(info.hbmpItem, menu.entrycget(index, "label"))

    def test_properties_show_relevant_fields_without_advanced(self) -> None:
        self.app.on_apply_template("basic_medium")
        tab = self.app.ribbon_model.children[0]
        group = tab.children[0]
        button = group.children[0]

        def field_labels(node: RibbonNode) -> list[str]:
            self.app._on_tree_select(node)
            return [w.cget("text") for w in self.app.prop_pane.form.winfo_children()
                    if isinstance(w, ttk.Label)]

        for node in (tab, group):
            labels = field_labels(node)
            self.assertIn("Position", labels)
            self.assertIn("KeyTip", labels)
            self.assertNotIn("ScreenTip", labels)
            self.assertNotIn("Advanced", labels)

        labels = field_labels(button)
        for label in ("Show Label", "Show Image", "ScreenTip", "Tooltip", "KeyTip"):
            self.assertIn(label, labels)
        self.assertNotIn("Position", labels)
        self.assertNotIn("Advanced", labels)

        dropdown = next(ch for grp in tab.children for ch in grp.children if ch.node_type == "dropDown")
        labels = field_labels(dropdown)
        self.assertIn("Size String", labels)
        self.assertNotIn("Show Image", labels)

    def test_position_choice_updates_xml_and_undo_redo(self) -> None:
        self.app.on_apply_template("basic_medium")
        tab = self.app.ribbon_model.children[0]
        self.app._on_tree_select(tab)
        position_label = next(w for w in self.app.prop_pane.form.winfo_children()
                              if isinstance(w, ttk.Label) and w.cget("text") == "Position")
        row = position_label.grid_info()["row"]
        position_frame = self.app.prop_pane.form.grid_slaves(row=row, column=1)[0]
        mode, target = [w for w in position_frame.winfo_children() if isinstance(w, ttk.Combobox)]
        self.assertEqual(mode.get(), "Default")
        self.assertEqual(str(target.cget("state")), "disabled")

        mode.set("After")
        mode.event_generate("<<ComboboxSelected>>")
        self.assertEqual(str(target.cget("state")), "normal")
        target.set("TabHome")
        target.event_generate("<<ComboboxSelected>>")
        self.assertEqual(tab.attributes.get("insertAfterMso"), "TabHome")
        self.assertNotIn("insertBeforeMso", tab.attributes)

        mode.set("Before")
        mode.event_generate("<<ComboboxSelected>>")
        self.assertNotIn("insertAfterMso", tab.attributes)
        self.assertEqual(tab.attributes.get("insertBeforeMso"), "TabHome")
        self.assertIn('insertBeforeMso="TabHome"', model_to_xml(self.app.ribbon_model))

        self.app.on_undo()
        tab = self.app.ribbon_model.children[0]
        self.assertEqual(tab.attributes.get("insertAfterMso"), "TabHome")
        self.app.on_redo()
        tab = self.app.ribbon_model.children[0]
        self.assertEqual(tab.attributes.get("insertBeforeMso"), "TabHome")

        self.app._on_tree_select(tab)
        position_label = next(w for w in self.app.prop_pane.form.winfo_children()
                              if isinstance(w, ttk.Label) and w.cget("text") == "Position")
        position_frame = self.app.prop_pane.form.grid_slaves(row=position_label.grid_info()["row"], column=1)[0]
        mode, target = [w for w in position_frame.winfo_children() if isinstance(w, ttk.Combobox)]
        self.assertEqual(mode.get(), "Before")
        self.assertEqual(target.get(), "TabHome")
        mode.set("Default")
        mode.event_generate("<<ComboboxSelected>>")
        self.assertNotIn("insertAfterMso", tab.attributes)
        self.assertNotIn("insertBeforeMso", tab.attributes)

    def test_merged_properties_commit_and_roundtrip_xml(self) -> None:
        self.app.on_apply_template("basic_medium")
        tab = self.app.ribbon_model.children[0]
        group = tab.children[0]
        button = group.children[0]
        dropdown = next(ch for grp in tab.children for ch in grp.children if ch.node_type == "dropDown")

        def edit(node: RibbonNode, label: str, value: str) -> None:
            self.app._on_tree_select(node)
            field_label = next(w for w in self.app.prop_pane.form.winfo_children()
                               if isinstance(w, ttk.Label) and w.cget("text") == label)
            widget = self.app.prop_pane.form.grid_slaves(row=field_label.grid_info()["row"], column=1)[0]
            if isinstance(widget, ttk.Combobox):
                widget.set(value)
                widget.event_generate("<<ComboboxSelected>>")
            else:
                widget.delete(0, "end")
                widget.insert(0, value)
                self.app.prop_pane.flush()

        edit(tab, "KeyTip", "T")
        edit(group, "KeyTip", "G")
        edit(button, "ScreenTip", "Run this command")
        edit(button, "KeyTip", "R")
        edit(button, "Show Label", "false")
        edit(button, "Show Image", "true")
        edit(dropdown, "Size String", "WWWWWW")

        xml = model_to_xml(self.app.ribbon_model)
        restored, errors = xml_to_model(xml)
        self.assertEqual(errors, [])
        restored_tab = restored.children[0]
        restored_group = restored_tab.children[0]
        restored_button = restored_group.children[0]
        restored_dropdown = next(ch for grp in restored_tab.children for ch in grp.children
                                 if ch.node_type == "dropDown")
        self.assertEqual(restored_tab.attributes.get("keytip"), "T")
        self.assertEqual(restored_group.attributes.get("keytip"), "G")
        self.assertEqual(restored_button.attributes.get("screentip"), "Run this command")
        self.assertEqual(restored_button.attributes.get("keytip"), "R")
        self.assertEqual(restored_button.attributes.get("showLabel"), "false")
        self.assertEqual(restored_button.attributes.get("showImage"), "true")
        self.assertEqual(restored_dropdown.attributes.get("sizeString"), "WWWWWW")

    def test_open_recent_dirty_guard_and_start_from_scratch_and_icon_hash(self) -> None:
        # startFromScratch alone must mark an otherwise empty document dirty
        self.assertFalse(self.app.is_dirty())
        self.app.apply_start_from_scratch(True)
        self.assertTrue(self.app.is_dirty())

        # Same-length icon byte replacement must still mark dirty
        self.app.on_apply_template("basic_medium")
        btn = self.app.ribbon_model.children[0].children[0].children[0]
        self.app.attach_custom_png(btn, "ico_a", b"\x89PNG\r\n\x1a\nAAAA")
        self.app._mark_saved()
        self.assertFalse(self.app.is_dirty())
        self.app.attach_custom_png(btn, "ico_a", b"\x89PNG\r\n\x1a\nBBBB")
        self.assertTrue(self.app.is_dirty())

        # Open Recent must call _confirm_discard_changes and abort if cancelled
        with patch.object(self.app, "_confirm_discard_changes", return_value=False) as mock_confirm, patch.object(
            self.app, "load_office_file"
        ) as mock_load:
            self.app._open_recent_file("dummy.xlsm")
            mock_confirm.assert_called_once()
            mock_load.assert_not_called()

    def test_structural_guards_launcher_ordering_and_paste_undo(self) -> None:
        # Paste into empty document then Undo must remove auto-created Tab/Group too
        sample_btn = RibbonNode("button", "btn_clip", "Clip")
        self.app._clipboard_node = sample_btn
        self.app.on_paste_node()
        self.assertEqual(len(self.app.ribbon_model.children), 1)
        self.app.on_undo()
        self.assertEqual(len(self.app.ribbon_model.children), 0)

        # Group with dialogBoxLauncher must keep launcher strictly last
        self.app.on_apply_template("advanced_all")
        grp = self.app.ribbon_model.children[0].children[0]
        launcher = grp.children[-1]
        self.assertEqual(launcher.node_type, "dialogBoxLauncher")

        # Reordering launcher upward or moving another control past launcher is prevented
        self.app.reorder_sibling_node(launcher, 0)
        self.assertIs(grp.children[-1], launcher)
        first_btn = grp.children[0]
        self.app.reorder_sibling_node(first_btn, len(grp.children) - 1)
        self.assertIs(grp.children[-1], launcher)

        # Duplicating launcher or inserting a new control keeps launcher last
        self.app.selected_node = launcher
        count_before = len(grp.children)
        self.app.on_duplicate_node()
        self.assertEqual(len(grp.children), count_before)

        self.app.selected_node = grp
        self.app.on_add_control("separator")
        self.assertIs(grp.children[-1], launcher)

    def test_filter_preserves_collapsed_state_and_syncs_hidden_selection(self) -> None:
        self.app.on_apply_template("basic_medium")
        tab = self.app.ribbon_model.children[0]
        grp = tab.children[0]
        btn = grp.children[0]

        # Collapse tab before filtering
        tab_iid = self.app.tree_pane._node_to_iid[id(tab)]
        self.app.tree_pane.tree.item(tab_iid, open=False)

        # Select btn, then filter to something that hides btn
        self.app.selected_node = btn
        self.app.tree_pane.filter_var.set("zz_no_match_zz")
        self.assertIs(self.app.selected_node, self.app.ribbon_model)

        # Pressing delete while hidden must NOT delete btn
        self.app.on_delete_node()
        self.assertIn(btn, grp.children)

        # Clearing filter restores collapsed state on tab
        self.app.tree_pane.filter_var.set("")
        restored_tab_iid = self.app.tree_pane._node_to_iid[id(tab)]
        self.assertFalse(bool(self.app.tree_pane.tree.item(restored_tab_iid, "open")))

    def test_onload_live_entry_flush_no_stub_buttons_and_close_resets_namespace_and_filter(self) -> None:
        self.app.set_xml_namespace(OFFICE_2007_NS)
        self.app._on_tree_select(self.app.ribbon_model)
        root_btns = [w.cget("text") for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Button)]
        self.assertNotIn("Stub", root_btns)

        self.app.tree_pane.insert_event_for_node(self.app.ribbon_model, "onLoad")
        self.assertEqual(self.app.selected_event[1], "onLoad")
        pane = self.app.vba_event_pane
        pane.macro_var.set("OnLiveTypedLoad")
        pane.on_apply_event_macro()
        self.app.on_copy_selected_vba_stub()
        self.assertIn("Sub OnLiveTypedLoad(ribbon As IRibbonUI)", self.app.clipboard_get())

        self.app.tree_pane.filter_var.set("some_filter")
        with patch.object(self.app, "_confirm_discard_changes", return_value=True):
            self.app.on_close_document()
        self.assertEqual(self.app.xml_namespace, OFFICE_2010_NS)
        self.assertEqual(self.app.tree_pane.filter_var.get(), "")

    def test_inline_items_rename_refreshes_listbox_and_mousewheel_targets_pointer(self) -> None:
        self.app.on_apply_template("basic_medium")
        dd = next(
            ch for ch in self.app.ribbon_model.children[0].children[1].children if ch.node_type == "dropDown"
        )
        self.app._on_tree_select(dd)
        lbs = [w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, tk.Listbox)]
        self.assertEqual(len(lbs), 1)
        lbs[0].selection_set(0)
        rename_btn = next(
            w
            for w in self._descendants(self.app.prop_pane.form)
            if isinstance(w, ttk.Button) and w.cget("text") == "Rename"
        )
        with patch.object(self.app, "ask_text", return_value="Executive Summary"):
            rename_btn.invoke()
        lbs_after = [w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, tk.Listbox)]
        self.assertIn("Executive Summary", lbs_after[0].get(0))

        # Windows WM_MOUSEWHEEL sends event.widget = focused widget (e.g. Treeview);
        # pointer over PropPane must still scroll PropPane via winfo_containing.
        self.app.geometry(f"{sum(self.app._pane_min_widths()) + 10}x420")
        self.app.deiconify()
        self.app.update()
        with patch("easy_ribbon_designer.ui.main_window.messagebox.askyesno", return_value=True):
            self.app.on_apply_template("advanced_all")
        gallery = next(ch for group in self.app.ribbon_model.children[0].children
                       for ch in group.children if ch.node_type == "gallery")
        self.app._on_tree_select(gallery)
        self.app.update()
        child_lbl = self.app.prop_pane.form.winfo_children()[0]
        x = child_lbl.winfo_rootx() + 5
        y = child_lbl.winfo_rooty() + 5
        ev = type("Ev", (), {"widget": self.app.tree_pane.tree, "x_root": x, "y_root": y, "delta": -120})()
        top_before = self.app.prop_pane._canvas.yview()[0]
        res = self.app.prop_pane._on_mousewheel(ev)
        self.app.update()
        self.assertEqual(res, "break")
        self.assertGreater(self.app.prop_pane._canvas.yview()[0], top_before)
        self.app.withdraw()

    def test_popup_dialogs_open_centered_on_main_window(self) -> None:
        self.app.deiconify()
        self.app.geometry("900x560+420+220")
        self.app.update()
        app_cx = self.app.winfo_x() + self.app.winfo_width() // 2
        app_cy = self.app.winfo_y() + self.app.winfo_height() // 2

        # 1. View XML & View VBA dialogs (centered AND bottom button row unclipped)
        for opener, key in ((self.app.on_view_xml, "xml"), (self.app.on_view_vba, "vba")):
            opener()
            self.app.update()
            dlg, _ = self.app._viewers[key]
            dlg_cx = dlg.winfo_x() + dlg.winfo_width() // 2
            dlg_cy = dlg.winfo_y() + dlg.winfo_height() // 2
            self.assertLessEqual(abs(dlg_cx - app_cx), 20, f"{key} dialog not horizontally centered")
            self.assertLessEqual(abs(dlg_cy - app_cy), 20, f"{key} dialog not vertically centered")
            close_btn = next(
                w for w in self._descendants(dlg) if isinstance(w, ttk.Button) and w.cget("text") == "Close"
            )
            btn_bar = close_btn.master
            self.assertGreaterEqual(btn_bar.winfo_height(), btn_bar.winfo_reqheight())
            self.assertGreaterEqual(close_btn.winfo_height(), close_btn.winfo_reqheight())
            dlg.destroy()

        # 2. Custom Icons dialog
        self.app.on_manage_icons()
        self.app.update()
        icon_dlg = next(w for w in self.app.winfo_children() if isinstance(w, tk.Toplevel))
        self.assertLessEqual(abs((icon_dlg.winfo_x() + icon_dlg.winfo_width() // 2) - app_cx), 20)
        self.assertLessEqual(abs((icon_dlg.winfo_y() + icon_dlg.winfo_height() // 2) - app_cy), 20)
        icon_dlg.destroy()

        # 3. Add Built-in Tab dialog (fallback ttk centering + Win32 native centering)
        captured: list[tuple[int, int]] = []

        def inspect_and_close(dlg: tk.Toplevel) -> None:
            dlg.update()
            captured.append((dlg.winfo_x() + dlg.winfo_width() // 2, dlg.winfo_y() + dlg.winfo_height() // 2))
            dlg.destroy()

        with patch("easy_ribbon_designer.ui.main_window.ask_choice_win32", return_value=(False, None)), patch.object(
            self.app, "wait_window", side_effect=inspect_and_close
        ):
            self.app.on_add_builtin_tab()
        self.assertEqual(len(captured), 1)
        self.assertLessEqual(abs(captured[0][0] - app_cx), 20)
        self.assertLessEqual(abs(captured[0][1] - app_cy), 20)
        self.app.withdraw()

    def test_toolbar_status_is_above_workspace(self) -> None:
        self.app.deiconify()
        self.app.update()

        # Toolbar buttons must not include 'Template' (only in Insert menu bar)
        top_children = [w for w in self.app.winfo_children() if w.winfo_manager() == "pack"]
        toolbar = min(top_children, key=lambda w: w.winfo_y())
        tb_btn_texts = [
            w.cget("text") for w in toolbar.winfo_children() if isinstance(w, ttk.Button)
        ]
        self.assertNotIn("Template", tb_btn_texts)
        self.assertIn("Validate", tb_btn_texts)

        status_bar = self.app.lbl_status.master
        self.assertLess(toolbar.winfo_y(), status_bar.winfo_y())
        self.assertLess(status_bar.winfo_y(), self.app.paned.winfo_y())
        self.assertIs(self.app.lbl_counts.master.master, self.app.tree_pane)
        self.app.set_status("Save failed", error=True)
        self.assertEqual(self.app.lbl_status.cget("text"), "Save failed")
        self.app.set_status("Saved", ok=True)
        self.assertEqual(self.app.lbl_status.cget("text"), "Saved")
        self.app.withdraw()

    def test_delete_confirmations_and_combobox_mousewheel_locked(self) -> None:
        # 1. TCombobox class MouseWheel/TouchpadScroll bindings must be disabled
        for seq in ("<MouseWheel>", "<Shift-MouseWheel>", "<Alt-MouseWheel>", "<TouchpadScroll>"):
            self.assertEqual(self.app.tk.call("bind", "TCombobox", seq), "")

        # Hovering & scrolling over a Combobox must not change its value
        self.app._on_tree_select(self.app.ribbon_model)
        cbs = [w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Combobox)]
        self.assertTrue(cbs)
        before_val = cbs[0].get()
        cbs[0].event_generate("<MouseWheel>", delta=-120)
        self.app.update_idletasks()
        self.assertEqual(cbs[0].get(), before_val)

        # 2. Inline item delete requires confirmation
        self.app.on_apply_template("basic_medium")
        dd = next(
            ch for ch in self.app.ribbon_model.children[0].children[1].children if ch.node_type == "dropDown"
        )
        item0 = dd.children[0]
        count_before = len(dd.children)
        with patch("easy_ribbon_designer.ui.main_window.messagebox.askyesno", return_value=False) as mock_no:
            self.app.delete_specific_node(item0, keep_selected=dd)
            mock_no.assert_called_once()
        self.assertEqual(len(dd.children), count_before)

        with patch("easy_ribbon_designer.ui.main_window.messagebox.askyesno", return_value=True) as mock_yes:
            self.app.delete_specific_node(item0, keep_selected=dd)
            mock_yes.assert_called_once()
        self.assertEqual(len(dd.children), count_before - 1)

        # 3. Custom icon delete requires confirmation even when icon is unused (0x)
        self.app.custom_icons["unused_ico"] = b"\x89PNG\r\n\x1a\nFAKE"
        self.app.on_manage_icons()
        icon_dlg = next(w for w in self.app.winfo_children() if isinstance(w, tk.Toplevel))
        tree = next(w for w in self._descendants(icon_dlg) if isinstance(w, ttk.Treeview))
        del_btn = next(
            w for w in self._descendants(icon_dlg) if isinstance(w, ttk.Button) and w.cget("text") == "Delete Selected"
        )
        self.assertEqual(tree.item(tree.selection()[0], "text"), "unused_ico")
        with patch("easy_ribbon_designer.ui.main_window.messagebox.askyesno", return_value=False) as mock_no:
            del_btn.invoke()
            mock_no.assert_called_once()
        self.assertIn("unused_ico", self.app.custom_icons)

        with patch("easy_ribbon_designer.ui.main_window.messagebox.askyesno", return_value=True) as mock_yes:
            del_btn.invoke()
            mock_yes.assert_called_once()
        self.assertNotIn("unused_ico", self.app.custom_icons)
        icon_dlg.destroy()

    def test_empty_id_restores_entry_live_viewer_sync_and_small_touchpad_delta(self) -> None:
        self.app.on_apply_template("basic_medium")
        btn = self.app.ribbon_model.children[0].children[0].children[0]
        self.app._on_tree_select(btn)

        # 1. Clearing Control ID restores original ID in the Entry instead of leaving it blank
        orig_id = btn.node_id
        self.app.apply_node_id(btn, "")
        self.assertEqual(btn.node_id, orig_id)
        entries = [w for w in self._descendants(self.app.prop_pane.form) if type(w) is ttk.Entry]
        self.assertEqual(entries[1].get(), orig_id)

        # 2. Open XML and VBA viewers auto-sync after in-place edits
        self.app.on_view_xml()
        self.app.on_view_vba()
        self.app.apply_node_label(btn, "Synced Label")
        self.app.apply_node_attr(btn, "onAction", "OnSyncedMacro")
        xml_dlg, xml_txt = self.app._viewers["xml"]
        vba_dlg, vba_txt = self.app._viewers["vba"]
        self.assertIn("Synced Label", xml_txt.get("1.0", "end-1c"))
        self.assertIn("Sub OnSyncedMacro(", vba_txt.get("1.0", "end-1c"))
        xml_dlg.destroy()
        vba_dlg.destroy()

        # 3. High-precision touchpad scroll (abs(delta) < 120) still scrolls PropPane
        self.app.geometry(f"{sum(self.app._pane_min_widths()) + 10}x420")
        self.app.deiconify()
        self.app.update()
        with patch("easy_ribbon_designer.ui.main_window.messagebox.askyesno", return_value=True):
            self.app.on_apply_template("advanced_all")
        gallery = next(ch for group in self.app.ribbon_model.children[0].children
                       for ch in group.children if ch.node_type == "gallery")
        self.app._on_tree_select(gallery)
        self.app.update()
        child_lbl = self.app.prop_pane.form.winfo_children()[0]
        ev = type(
            "Ev",
            (),
            {
                "widget": self.app.tree_pane.tree,
                "x_root": child_lbl.winfo_rootx() + 5,
                "y_root": child_lbl.winfo_rooty() + 5,
                "delta": -30,
            },
        )()
        top_before = self.app.prop_pane._canvas.yview()[0]
        self.assertEqual(self.app.prop_pane._on_mousewheel(ev), "break")
        self.app.update()
        self.assertGreater(self.app.prop_pane._canvas.yview()[0], top_before)
        self.app.withdraw()

    def test_button_height_matches_inputs_and_more_menu_opens_above_button(self) -> None:
        self.app.on_apply_template("basic_medium")
        btn_node = self.app.ribbon_model.children[0].children[0].children[0]
        self.app._on_tree_select(btn_node)
        self.app.deiconify()
        self.app.geometry("900x560+200+200")
        self.app.update()

        entries = [w for w in self._descendants(self.app.prop_pane.form) if type(w) is ttk.Entry]
        combos = [w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Combobox)]
        prop_btns = [w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Button)]
        more_btn = self.app.tree_pane.btn_more

        # Match native Windows 10 control heights at 96 DPI (Button=23px like MessageBoxW, Entry/Combobox=21px)
        self.assertEqual(prop_btns[0].winfo_reqheight(), 23)
        self.assertEqual(entries[0].winfo_reqheight(), 21)
        self.assertEqual(combos[0].winfo_reqheight(), 21)
        self.assertEqual(more_btn.winfo_reqheight(), 23)
        self.assertEqual(self.app.tree_pane.ent_filter.winfo_reqheight(), 21)

        with patch.object(self.app.tree_pane._more_menu, "show") as show:
            self.app.tree_pane._open_more_menu()
            show.assert_called_once_with(above=more_btn)

        # Unified focus styling across main app: TButton blue outline on FocusIn,
        # readonly TCombobox without solid blue highlight slab, tk.Listbox uses #0078D7,
        # and TreePane bottom bar buttons have left-to-right Tab order.
        more_btn.event_generate("<FocusIn>")
        self.assertTrue(more_btn.instate(["alternate"]))
        more_btn.event_generate("<FocusOut>")
        self.assertFalse(more_btn.instate(["alternate"]))

        style = ttk.Style(self.app)
        if style.theme_use() == "vista":
            cb_sel_bg = dict(style.map("TCombobox", "selectbackground"))
            self.assertEqual(cb_sel_bg.get("readonly"), "SystemWindow")

        dd = next(
            ch for ch in self.app.ribbon_model.children[0].children[1].children if ch.node_type == "dropDown"
        )
        self.app._on_tree_select(dd)
        self.app.update()
        lbs = [w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, tk.Listbox)]
        self.assertEqual(lbs[0].cget("highlightcolor"), "#0078D7")
        item_btns_frame = next(
            w.master
            for w in self._descendants(lbs[0].master)
            if isinstance(w, ttk.Button) and w.cget("text") == "+ Add"
        )
        # Listbox matches the visible top/bottom edges of the 3-button column (1px inset aligns with vista buttons)
        self.assertEqual(lbs[0].winfo_height(), item_btns_frame.winfo_height() - 2)

        bar = self.app.tree_pane.btn_more.master
        bar_btn_texts = [w.cget("text") for w in self._descendants(bar) if isinstance(w, ttk.Button)]
        self.assertEqual(bar_btn_texts, ["+ Tab", "+ Group", "+ Button", "+ More â–´", "â†‘", "â†“", "Del"])
        self.app.withdraw()

    def test_custom_icon_thumbnails_survive_cache_eviction(self) -> None:
        for i in range(35):
            image = tk.PhotoImage(master=self.app, width=48, height=32)
            image.put(f"#{i:02x}80ff", to=(0, 0, 48, 32))
            self.app.custom_icons[f"Icon{i:02d}"] = _png_bytes(image)
        self.app.on_manage_icons()
        dialog = next(w for w in self.app.winfo_children() if isinstance(w, tk.Toplevel))
        tree = next(w for w in self._descendants(dialog) if isinstance(w, ttk.Treeview))
        self.assertEqual(len(tree.get_children()), 35)
        for i, row in enumerate(tree.get_children()):
            self.assertEqual(tree.item(row, "text"), f"Icon{i:02d}")
            name = tree.item(row, "image")[0]
            self.assertEqual(self.app.tk.call("image", "width", name), 24)
            self.assertEqual(self.app.tk.call(name, "get", 12, 12), (i, 128, 255))
            self.assertTrue(self.app.tk.call(name, "transparency", "get", 12, 1))
        dialog.destroy()

    def test_browse_png_validates_before_updating_control(self) -> None:
        self.app.on_apply_template("basic_medium")
        button = self.app.ribbon_model.children[0].children[0].children[0]
        self.app._on_tree_select(button)
        pane = self.app.prop_pane
        with tempfile.TemporaryDirectory() as folder, \
             patch("easy_ribbon_designer.ui.prop_pane.filedialog.askopenfilename") as browse, \
             patch("easy_ribbon_designer.ui.prop_pane.messagebox.showerror") as error, \
             patch("easy_ribbon_designer.ui.prop_pane.messagebox.askyesno", return_value=False) as confirm:
            path = os.path.join(folder, "sample.png")
            browse.return_value = path
            with open(path, "wb") as stream:
                stream.write(b"\x89PNG\r\n\x1a\nFAKEPNG")
            before = dict(button.attributes)
            pane._browse_png(button)
            error.assert_called_once()
            confirm.assert_not_called()
            for size, width, height in (("normal", 32, 32), ("large", 32, 16)):
                button.attributes["size"] = size
                image = tk.PhotoImage(master=self.app, width=width, height=height)
                image.write(path, format="png")
                pane._browse_png(button)
                self.assertIn(f"{width} Ã— {height}", confirm.call_args.args[1])
                self.assertEqual("not square" in confirm.call_args.args[1], width != height)
                self.assertFalse(self.app.custom_icons)
                self.assertEqual(button.attributes, {**before, "size": size})
            confirm.return_value = True
            pane._browse_png(button)
            with open(path, "rb") as stream:
                self.assertEqual(self.app.custom_icons[button.attributes["image"]], stream.read())

    def test_embedded_png_checked_against_target_control(self) -> None:
        self.app.on_apply_template("basic_medium")
        button = self.app.ribbon_model.children[0].children[0].children[0]
        button.attributes["size"] = "large"
        self.app._on_tree_select(button)
        before = dict(button.attributes)
        with patch.object(self.app, "ask_choice", return_value=0), \
             patch("easy_ribbon_designer.ui.prop_pane.messagebox.showerror") as error, \
             patch("easy_ribbon_designer.ui.prop_pane.messagebox.askyesno", return_value=False) as confirm:
            self.app.custom_icons["icon"] = b"invalid"
            self.app.prop_pane._pick_existing_png(button)
            error.assert_called_once()
            confirm.assert_not_called()
            self.app.custom_icons["icon"] = _png_bytes(tk.PhotoImage(master=self.app, width=16, height=16))
            self.app.prop_pane._pick_existing_png(button)
            self.assertIn("32 Ã— 32", confirm.call_args.args[1])
            self.assertEqual(button.attributes, before)

    def test_pick_existing_custom_png_from_embedded_icons(self) -> None:
        self.app.on_apply_template("basic_medium")
        grp = self.app.ribbon_model.children[0].children[0]
        btn1, btn2 = grp.children[0], grp.children[1]

        # 1. With no embedded icons yet, Pick... button is disabled
        self.app._on_tree_select(btn2)
        pick_btn = next(
            w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Button) and w.cget("text") == "Pick..."
        )
        self.assertTrue(pick_btn.instate(["disabled"]))

        # 2. Embed a PNG on btn1, then select btn2 and pick that embedded PNG via Pick...
        self.app._on_tree_select(btn1)
        size = 32 if btn2.attributes.get("size") == "large" else 16
        png_bytes = _png_bytes(tk.PhotoImage(master=self.app, width=size, height=size))
        self.app.attach_custom_png(btn1, "ico_shared", png_bytes)
        self.app._on_tree_select(btn2)
        pick_btn = next(
            w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Button) and w.cget("text") == "Pick..."
        )
        self.assertFalse(pick_btn.instate(["disabled"]))

        with patch.object(self.app, "ask_choice", return_value=0) as mock_pick:
            pick_btn.invoke()
            mock_pick.assert_called_once()
        self.assertEqual(btn2.attributes.get("image"), "ico_shared")
        self.assertNotIn("imageMso", btn2.attributes)

        # 3. Re-picking the same icon is a no-op (no redundant Undo entry)
        undo_before = len(self.app._undo_stack)
        pick_btn = next(
            w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Button) and w.cget("text") == "Pick..."
        )
        with patch.object(self.app, "ask_choice", return_value=0):
            pick_btn.invoke()
        self.assertEqual(len(self.app._undo_stack), undo_before)

    def test_contextual_button_and_menu_enable_disable_states(self) -> None:
        tp = self.app.tree_pane

        def is_disabled(btn: ttk.Button) -> bool:
            return btn.instate(["disabled"])

        # 1. Fresh Untitled empty document: destructive/navigation/history/save controls disabled
        self.assertTrue(is_disabled(self.app.btn_save))
        self.assertTrue(is_disabled(self.app.btn_undo))
        self.assertTrue(is_disabled(self.app.btn_redo))
        self.assertTrue(is_disabled(tp.btn_clear_filter))
        self.assertTrue(is_disabled(tp.btn_expand_all))
        self.assertTrue(is_disabled(tp.btn_collapse_all))
        self.assertTrue(is_disabled(tp.btn_move_up))
        self.assertTrue(is_disabled(tp.btn_move_down))
        self.assertTrue(is_disabled(tp.btn_delete))

        self.app._sync_file_menu()
        self.assertEqual(self.app._m_file.entrycget("Save", "state"), "disabled")
        self.assertEqual(self.app._m_file.entrycget("Save As...", "state"), "disabled")
        self.assertEqual(self.app._m_file.entrycget("Close Document", "state"), "disabled")

        self.app._sync_edit_menu()
        for lbl in ("Undo", "Redo", "Copy Node", "Paste Node", "Duplicate Node", "Rename", "Move Up", "Move Down", "Delete"):
            self.assertEqual(self.app._m_edit.entrycget(lbl, "state"), "disabled", lbl)

        # 2. Load an Office file + advanced_all template
        with tempfile.TemporaryDirectory() as tmp:
            xlsm = os.path.join(tmp, "ctx.xlsm")
            _make_dummy_xlsm(xlsm)
            self.assertTrue(self.app.load_office_file(xlsm))
            self.assertFalse(is_disabled(self.app.btn_save))
            self.assertTrue(is_disabled(self.app.btn_undo))

            self.app.on_apply_template("advanced_all")
            self.assertFalse(is_disabled(self.app.btn_undo))
            self.assertTrue(is_disabled(self.app.btn_redo))
            self.assertFalse(is_disabled(tp.btn_expand_all))
            self.assertFalse(is_disabled(tp.btn_collapse_all))

            self.app._sync_file_menu()
            self.assertEqual(self.app._m_file.entrycget("Save", "state"), "normal")
            self.assertEqual(self.app._m_file.entrycget("Close Document", "state"), "normal")

            # 3. Undo / Redo button toggle
            self.app.on_undo()
            self.assertFalse(is_disabled(self.app.btn_redo))
            self.app.on_redo()
            self.assertTrue(is_disabled(self.app.btn_redo))

            # 4. Filter clear button toggles with filter_var
            tp.filter_var.set("btn")
            self.assertFalse(is_disabled(tp.btn_clear_filter))
            tp.filter_var.set("")
            self.assertTrue(is_disabled(tp.btn_clear_filter))

            # 5. Reorder/Delete/Edit states respect schema invariants (root, group w/ launcher, splitButton)
            tab = self.app.ribbon_model.children[0]
            grp = tab.children[0]
            first_btn = grp.children[0]
            before_launcher = grp.children[-2]
            launcher = grp.children[-1]
            split_child = grp.children[2].children[0]
            self.assertEqual(launcher.node_type, "dialogBoxLauncher")

            self.app._on_tree_select(self.app.ribbon_model)
            self.assertTrue(is_disabled(tp.btn_move_up))
            self.assertTrue(is_disabled(tp.btn_move_down))
            self.assertTrue(is_disabled(tp.btn_delete))

            self.app._on_tree_select(first_btn)
            self.assertTrue(is_disabled(tp.btn_move_up))
            self.assertFalse(is_disabled(tp.btn_move_down))
            self.assertFalse(is_disabled(tp.btn_delete))

            # Control immediately before dialogBoxLauncher cannot move down past launcher
            self.app._on_tree_select(before_launcher)
            self.assertFalse(is_disabled(tp.btn_move_up))
            self.assertTrue(is_disabled(tp.btn_move_down))

            # dialogBoxLauncher itself cannot move or duplicate or rename, but can be deleted
            self.app._on_tree_select(launcher)
            self.assertTrue(is_disabled(tp.btn_move_up))
            self.assertTrue(is_disabled(tp.btn_move_down))
            self.assertFalse(is_disabled(tp.btn_delete))
            self.app._sync_edit_menu()
            self.assertEqual(self.app._m_edit.entrycget("Duplicate Node", "state"), "disabled")
            self.assertEqual(self.app._m_edit.entrycget("Rename", "state"), "disabled")

            # splitButton child cannot move or duplicate
            self.app._on_tree_select(split_child)
            self.assertTrue(is_disabled(tp.btn_move_up))
            self.assertTrue(is_disabled(tp.btn_move_down))
            self.app._sync_edit_menu()
            self.assertEqual(self.app._m_edit.entrycget("Duplicate Node", "state"), "disabled")

            # Copy enables Paste in Edit menu
            self.app._on_tree_select(first_btn)
            self.app._sync_edit_menu()
            self.assertEqual(self.app._m_edit.entrycget("Paste Node", "state"), "disabled")
            self.app.on_copy_node()
            self.app._sync_edit_menu()
            self.assertEqual(self.app._m_edit.entrycget("Paste Node", "state"), "normal")

            # + More menu "Item (for DropDown)" enabled only on item containers/items
            self.assertFalse(self.app._can_add_item(first_btn))
            dd = next(ch for ch in tab.children[1].children if ch.node_type == "dropDown")
            self.assertTrue(self.app._can_add_item(dd))
            self.assertTrue(self.app._can_add_item(dd.children[0]))

            # PropPane Items Rename/Delete enabled when items exist, disabled when empty
            self.app._on_tree_select(dd)
            ren_btn = next(
                w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Button) and w.cget("text") == "Rename"
            )
            del_btn = next(
                w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Button) and w.cget("text") == "Delete"
            )
            self.assertFalse(is_disabled(ren_btn))
            self.assertFalse(is_disabled(del_btn))

            dd.children.clear()
            self.app.prop_pane.refresh(dd)
            ren_btn = next(
                w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Button) and w.cget("text") == "Rename"
            )
            del_btn = next(
                w for w in self._descendants(self.app.prop_pane.form) if isinstance(w, ttk.Button) and w.cget("text") == "Delete"
            )
            self.assertTrue(is_disabled(ren_btn))
            self.assertTrue(is_disabled(del_btn))

            # 6. Closing document resets Save/Undo/Redo/Tree actions back to disabled
            self.app._mark_saved()
            self.app.on_close_document()
            self.assertTrue(is_disabled(self.app.btn_save))
            self.assertTrue(is_disabled(self.app.btn_undo))
            self.assertTrue(is_disabled(self.app.btn_redo))
            self.assertTrue(is_disabled(tp.btn_expand_all))
            self.assertTrue(is_disabled(tp.btn_delete))

    def test_auto_derive_id_and_clone_never_stack_type_prefixes(self) -> None:
        self.app.on_apply_template("advanced_all")
        tab = self.app.ribbon_model.children[0]
        grp0 = tab.children[0]

        # 1. Separator: repeated Auto on sep_Utilities001, sepUtilities001, or separator_9 never stacks prefix
        sep = RibbonNode("separator", "sep_Utilities001", "")
        grp0.add_child(sep)
        for _ in range(5):
            self.app.prop_pane._auto_derive_id(sep)
        self.assertEqual(sep.node_id, "sep_Utilities001")

        sep_camel = RibbonNode("separator", "sepUtilities002", "")
        grp0.add_child(sep_camel)
        for _ in range(5):
            self.app.prop_pane._auto_derive_id(sep_camel)
        self.assertEqual(sep_camel.node_id, "sep_Utilities002")

        sep_legacy = RibbonNode("separator", "separator_9", "")
        grp0.add_child(sep_legacy)
        for _ in range(3):
            self.app.prop_pane._auto_derive_id(sep_legacy)
        self.assertEqual(sep_legacy.node_id, "sep_9")

        # 2. menuSeparator uses title when present, stays idempotent when empty
        msep_titled = RibbonNode("menuSeparator", "msep_1", "")
        msep_titled.attributes["title"] = "Export Tools"
        grp0.children[3].add_child(msep_titled)
        for _ in range(3):
            self.app.prop_pane._auto_derive_id(msep_titled)
        self.assertEqual(msep_titled.node_id, "msep_ExportTools")

        msep_blank = RibbonNode("menuSeparator", "msep_5", "")
        grp0.children[3].add_child(msep_blank)
        for _ in range(3):
            self.app.prop_pane._auto_derive_id(msep_blank)
        self.assertEqual(msep_blank.node_id, "msep_5")

        # 3. splitButton & its child menu derive from child button label and stay idempotent
        split_btn = grp0.children[2]
        split_menu = next(ch for ch in split_btn.children if ch.node_type == "menu")
        for _ in range(3):
            self.app.prop_pane._auto_derive_id(split_btn)
            self.app.prop_pane._auto_derive_id(split_menu)
        self.assertFalse(split_btn.node_id.startswith("spl_Spl"))
        self.assertFalse(split_menu.node_id.startswith("mnu_Mnu"))

        # 4. box (camelCase boxAdvHoriz -> box_AdvHoriz) & label-less button stay idempotent & clean on clone()
        box = tab.children[2].children[2]
        for _ in range(4):
            self.app.prop_pane._auto_derive_id(box)
        self.assertEqual(box.node_id, "box_AdvHoriz")

        btn_no_lbl = RibbonNode("button", "btn_IconOnly", "")
        grp0.add_child(btn_no_lbl)
        for _ in range(4):
            self.app.prop_pane._auto_derive_id(btn_no_lbl)
        self.assertEqual(btn_no_lbl.node_id, "btn_IconOnly")

        used = self.app.collect_all_ids()
        cloned_box = box.clone(used_ids=used)
        cloned_btn = btn_no_lbl.clone(used_ids=used)
        cloned_split = split_btn.clone(used_ids=used)
        self.assertEqual(cloned_box.node_id, "box_AdvHoriz_2")
        self.assertEqual(cloned_btn.node_id, "btn_IconOnly_2")
        self.assertFalse(cloned_split.node_id.startswith("spl_Spl"))

    def test_ctrl_f_filter_escape_open_in_office_and_window_size_persistence(self) -> None:
        from pathlib import Path
        from easy_ribbon_designer import config as cfg

        # 1. Ctrl+F focuses & selects filter; Esc clears filter and returns focus to Treeview
        self.app.deiconify()
        self.app.update()
        self.app.tree_pane.filter_var.set("Export")
        self.app.tree_pane.focus_filter()
        self.app.update()
        self.assertIs(self.app.focus_get(), self.app.tree_pane.ent_filter)
        self.assertTrue(self.app.tree_pane.ent_filter.selection_present())

        self.assertEqual(self.app.tree_pane._on_filter_escape(), "break")
        self.app.update()
        self.assertEqual(self.app.tree_pane.filter_var.get(), "")
        self.assertIs(self.app.focus_get(), self.app.tree_pane.tree)
        self.app.withdraw()

        # 2. Open in Office menu state + dirty prompt + os.startfile invocation
        self.app._sync_file_menu()
        self.assertEqual(self.app._m_file.entrycget("Open in Office", "state"), "disabled")

        with tempfile.TemporaryDirectory() as tmp:
            xlsm = os.path.join(tmp, "launch.xlsm")
            _make_dummy_xlsm(xlsm)
            self.assertTrue(self.app.load_office_file(xlsm))
            self.app._sync_file_menu()
            self.assertEqual(self.app._m_file.entrycget("Open in Office", "state"), "normal")

            # Clean file opens directly via os.startfile
            with patch("easy_ribbon_designer.ui.main_window.os.startfile") as mock_start:
                self.app.on_open_in_office()
                mock_start.assert_called_once_with(os.path.abspath(xlsm))

            # Dirty file: Cancel aborts launch; Yes saves first then launches
            self.app.on_apply_template("basic_medium")
            self.assertTrue(self.app.is_dirty())
            with patch("easy_ribbon_designer.ui.main_window.messagebox.askyesnocancel", return_value=None), patch(
                "easy_ribbon_designer.ui.main_window.os.startfile"
            ) as mock_start:
                self.app.on_open_in_office()
                mock_start.assert_not_called()

            with patch("easy_ribbon_designer.ui.main_window.messagebox.askyesnocancel", return_value=True), patch(
                "easy_ribbon_designer.ui.main_window.os.startfile"
            ) as mock_start:
                self.app.on_open_in_office()
                mock_start.assert_called_once_with(os.path.abspath(xlsm))
            self.assertFalse(self.app.is_dirty())

            # 3. Window size, PanedWindow min-width clamping, & sash ratio persistence
            prev_override = cfg._SETTINGS_PATH_OVERRIDE
            cfg._SETTINGS_PATH_OVERRIDE = Path(tmp) / "settings.json"
            try:
                self.app.deiconify()
                self.app.geometry("1024x640+100+100")
                self.app.update()
                min_left, min_right = self.app._pane_min_widths()
                self.assertGreaterEqual(min_left, self.app.tree_pane.min_required_width())
                self.assertGreaterEqual(min_right, 360)

                # Dragging sash too far left or right clamps cleanly to pane min-widths
                self.app.paned.sashpos(0, 120)
                self.app._clamp_sash()
                self.assertEqual(self.app.paned.sashpos(0), min_left)

                pw = self.app.paned.winfo_width()
                self.app.paned.sashpos(0, pw - 80)
                self.app._clamp_sash()
                self.assertEqual(self.app.paned.sashpos(0), pw - min_right)

                self.app.paned.sashpos(0, 440)
                self.app.update()
                self.app._persist_window_size()
                self.app.withdraw()
                self.assertEqual(cfg.get_window_size(), (1024, 640))
                saved_ratio = cfg.get_sash_ratio()
                self.assertIsNotNone(saved_ratio)
                self.assertAlmostEqual(saved_ratio, 440 / 1024, places=2)

                reopened = EasyRibbonDesigner()
                try:
                    reopened.update()
                    geom_size = reopened.geometry().split("+", 1)[0]
                    self.assertEqual(geom_size, "1024x640")
                    self.assertLessEqual(abs(reopened.paned.sashpos(0) - 440), 4)
                finally:
                    reopened.destroy()
            finally:
                cfg._SETTINGS_PATH_OVERRIDE = prev_override

    def test_native_win32_and_ttk_fallback_ask_text_dialogs(self) -> None:
        import ctypes
        from ctypes import wintypes
        import sys
        from easy_ribbon_designer.ui.native_dialog import (
            _CB_SETCURSEL,
            _EM_GETRECT,
            _ICON_SMALL,
            _IDC_EDIT,
            _IDCANCEL,
            _IDOK,
            _WM_COMMAND,
            _WM_GETICON,
            _BM_GETCHECK,
            _BM_SETCHECK,
            ask_checkbox_win32,
            ask_choice_win32,
            ask_text_win32,
        )

        # 1. Real Win32 native modal dialog (on Windows)
        if sys.platform == "win32":
            u32 = ctypes.windll.user32
            u32.GetDlgItem.argtypes = [wintypes.HWND, ctypes.c_int]
            u32.GetDlgItem.restype = wintypes.HWND
            u32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
            u32.GetClientRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
            u32.GetWindowLongW.argtypes = [wintypes.HWND, ctypes.c_int]
            u32.GetWindowLongW.restype = ctypes.c_long
            u32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
            u32.SendMessageW.restype = ctypes.c_ssize_t
            u32.SetDlgItemTextW.argtypes = [wintypes.HWND, ctypes.c_int, wintypes.LPCWSTR]
            u32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]

            win32_obs: dict[str, int] = {}

            def uncheck_and_accept(hwnd, control):
                win32_obs["initial_check"] = u32.SendMessageW(control, _BM_GETCHECK, 0, 0)
                u32.SendMessageW(control, _BM_SETCHECK, 0, 0)
                u32.PostMessageW(hwnd, _WM_COMMAND, _IDOK, 0)

            handled, enabled = ask_checkbox_win32(
                self.app, "VBA Settings", "When opening a macro-enabled file:",
                "Auto Scan VBA on Open", checked=True, _on_init=uncheck_and_accept,
            )
            self.assertTrue(handled)
            self.assertEqual(win32_obs["initial_check"], 1)
            self.assertIs(enabled, False)

            def on_init_ok(hwnd: int, h_edit: int) -> None:
                h_ok = u32.GetDlgItem(hwnd, _IDOK)
                h_cancel = u32.GetDlgItem(hwnd, _IDCANCEL)
                # Verify title-bar icon inherited and single-line EDIT text vertically centered
                win32_obs["ico_sm"] = int(u32.SendMessageW(hwnd, _WM_GETICON, _ICON_SMALL, 0))
                win32_obs["has_dlgmodalframe"] = int(bool(u32.GetWindowLongW(hwnd, -20) & 1))
                crc = wintypes.RECT()
                erc = wintypes.RECT()
                edit_wrc = wintypes.RECT()
                ok_wrc = wintypes.RECT()
                u32.GetWindowRect(h_edit, ctypes.byref(edit_wrc))
                u32.GetWindowRect(h_ok, ctypes.byref(ok_wrc))
                u32.GetClientRect(h_edit, ctypes.byref(crc))
                u32.SendMessageW(h_edit, _EM_GETRECT, 0, ctypes.addressof(erc))
                win32_obs["edit_h"] = edit_wrc.bottom - edit_wrc.top
                win32_obs["ok_w"] = ok_wrc.right - ok_wrc.left
                win32_obs["ok_h"] = ok_wrc.bottom - ok_wrc.top
                win32_obs["edit_top_pad"] = erc.top
                win32_obs["edit_bot_pad"] = crc.bottom - erc.bottom
                # Verify real Win32 DM_SETDEFID moves BS_DEFPUSHBUTTON dynamically with Tab focus
                win32_obs["init_ok_bs"] = u32.GetWindowLongW(h_ok, -16) & 0xF
                win32_obs["init_cancel_bs"] = u32.GetWindowLongW(h_cancel, -16) & 0xF
                u32.SendMessageW(hwnd, 0x0028, h_cancel, 1)  # WM_NEXTDLGCTL -> Cancel
                win32_obs["cancel_focus_ok_bs"] = u32.GetWindowLongW(h_ok, -16) & 0xF
                win32_obs["cancel_focus_cancel_bs"] = u32.GetWindowLongW(h_cancel, -16) & 0xF
                u32.SendMessageW(hwnd, 0x0028, h_edit, 1)  # WM_NEXTDLGCTL -> Edit
                win32_obs["edit_focus_ok_bs"] = u32.GetWindowLongW(h_ok, -16) & 0xF
                u32.SetDlgItemTextW(hwnd, _IDC_EDIT, "BÃ¡o CÃ¡o Má»›i")
                u32.PostMessageW(hwnd, _WM_COMMAND, _IDOK, 0)

            handled, val = ask_text_win32(self.app, "Add Tab", "Tab label:", initialvalue="My Tools", _on_init=on_init_ok)
            self.assertTrue(handled)
            self.assertEqual(val, "BÃ¡o CÃ¡o Má»›i")
            self.assertGreater(win32_obs["ico_sm"], 0)
            self.assertEqual(win32_obs["has_dlgmodalframe"], 0)
            self.assertEqual(win32_obs["edit_top_pad"], win32_obs["edit_bot_pad"])
            self.assertEqual(win32_obs["edit_h"], 21)
            self.assertEqual((win32_obs["ok_w"], win32_obs["ok_h"]), (75, 23))
            self.assertEqual(win32_obs["init_ok_bs"], 1)
            self.assertEqual(win32_obs["init_cancel_bs"], 0)
            self.assertEqual(win32_obs["cancel_focus_ok_bs"], 0)
            self.assertEqual(win32_obs["cancel_focus_cancel_bs"], 1)
            self.assertEqual(win32_obs["edit_focus_ok_bs"], 1)

            def on_init_cancel(hwnd: int, _h_edit: int) -> None:
                u32.PostMessageW(hwnd, _WM_COMMAND, _IDCANCEL, 0)

            handled_c, val_c = ask_text_win32(
                self.app, "Rename", "New label:", initialvalue="Old", _on_init=on_init_cancel
            )
            self.assertTrue(handled_c)
            self.assertIsNone(val_c)

            # 1b. Real Win32 native ComboBox dialog (Add Built-in Tab):
            # matches input dialog geometry AND never double-focuses dropdown + Add button
            choice_obs: dict[str, int] = {}

            def on_init_choice(hwnd: int, h_combo: int) -> None:
                drc = wintypes.RECT()
                h_ok = u32.GetDlgItem(hwnd, _IDOK)
                h_cancel = u32.GetDlgItem(hwnd, _IDCANCEL)
                brc = wintypes.RECT()
                u32.GetWindowRect(hwnd, ctypes.byref(drc))
                u32.GetWindowRect(h_ok, ctypes.byref(brc))
                choice_obs["dlg_w"] = drc.right - drc.left
                choice_obs["ok_w"] = brc.right - brc.left
                choice_obs["ok_h"] = brc.bottom - brc.top
                choice_obs["ico_sm"] = int(u32.SendMessageW(hwnd, _WM_GETICON, _ICON_SMALL, 0))
                # While dropdown has focus, Add button must NOT also show BS_DEFPUSHBUTTON
                choice_obs["init_ok_bs"] = u32.GetWindowLongW(h_ok, -16) & 0xF
                choice_obs["init_cancel_bs"] = u32.GetWindowLongW(h_cancel, -16) & 0xF
                u32.SendMessageW(h_combo, _CB_SETCURSEL, 1, 0)
                u32.PostMessageW(hwnd, _WM_COMMAND, _IDOK, 0)

            c_ok, c_idx = ask_choice_win32(
                self.app,
                "Add Built-in Tab",
                "Select an Office built-in tab (idMso):",
                ["Home (TabHome)", "Insert (TabInsert)"],
                ok_text="Add",
                _on_init=on_init_choice,
            )
            self.assertTrue(c_ok)
            self.assertEqual(c_idx, 1)
            self.assertEqual((choice_obs["ok_w"], choice_obs["ok_h"]), (75, 23))
            self.assertGreater(choice_obs["ico_sm"], 0)
            self.assertEqual(choice_obs["init_ok_bs"], 0)
            self.assertEqual(choice_obs["init_cancel_bs"], 0)

            c_ok_cancel, c_idx_cancel = ask_choice_win32(
                self.app,
                "Add Built-in Tab",
                "Select an Office built-in tab (idMso):",
                ["Home (TabHome)", "Insert (TabInsert)"],
                ok_text="Add",
                _on_init=on_init_cancel,
            )
            self.assertTrue(c_ok_cancel)
            self.assertIsNone(c_idx_cancel)

        # End-to-end on_add_builtin_tab adds selected idMso tab
        with patch.object(self.app, "ask_choice", return_value=0):
            self.app.on_add_builtin_tab()
        self.assertTrue(any(t.attributes.get("idMso") == "TabHome" for t in self.app.ribbon_model.children))

        # 2. ttk fallback dialog: pure ttk, correct Tab order, dynamic default outline, OK & Cancel
        observed: dict[str, object] = {}

        def accept_dialog() -> None:
            dlg = next(w for w in self.app.winfo_children() if isinstance(w, tk.Toplevel))
            desc = self._descendants(dlg)
            observed["resizable"] = dlg.resizable()
            observed["has_classic_tk"] = any(
                type(w) in (tk.Frame, tk.Label, tk.Entry, tk.Button) for w in desc
            )
            ent = next(w for w in desc if type(w) is ttk.Entry)
            btns = [w for w in desc if isinstance(w, ttk.Button)]
            observed["btn_order"] = [b.cget("text") for b in btns]
            ok_btn, cancel_btn = btns[0], btns[1]
            # Verify FocusIn moves default outline dynamically between OK and Cancel
            cancel_btn.event_generate("<FocusIn>")
            observed["cancel_default_on_focus"] = (str(ok_btn.cget("default")), str(cancel_btn.cget("default")))
            ent.event_generate("<FocusIn>")
            observed["entry_default_on_focus"] = (str(ok_btn.cget("default")), str(cancel_btn.cget("default")))
            observed["initial"] = ent.get()
            observed["selected"] = ent.selection_present()
            observed["entry_h"] = ent.winfo_reqheight()
            observed["btn_h"] = ok_btn.winfo_reqheight()
            ent.delete(0, "end")
            ent.insert(0, "Custom Tools")
            ok_btn.invoke()

        self.app.after(20, accept_dialog)
        with patch("easy_ribbon_designer.ui.main_window.ask_text_win32", return_value=(False, None)):
            res = self.app.ask_text("Add Tab", "Tab label:", initialvalue="My Tools")
        self.assertEqual(res, "Custom Tools")
        self.assertEqual(observed["resizable"], (False, False))
        self.assertFalse(observed["has_classic_tk"])
        self.assertEqual(observed["btn_order"], ["OK", "Cancel"])
        self.assertEqual(observed["cancel_default_on_focus"], ("normal", "active"))
        self.assertEqual(observed["entry_default_on_focus"], ("active", "normal"))
        self.assertEqual(observed["initial"], "My Tools")
        self.assertTrue(observed["selected"])
        self.assertEqual(observed["entry_h"], 21)
        self.assertEqual(observed["btn_h"], 23)

        def cancel_dialog() -> None:
            dlg = next(w for w in self.app.winfo_children() if isinstance(w, tk.Toplevel))
            cancel_btn = next(
                w for w in self._descendants(dlg) if isinstance(w, ttk.Button) and w.cget("text") == "Cancel"
            )
            cancel_btn.invoke()

        self.app.after(20, cancel_dialog)
        self.assertIsNone(self.app._ask_text_ttk("Rename", "New label:", initialvalue="Old"))


if __name__ == "__main__":
    unittest.main()
