import unittest
from unittest.mock import MagicMock, patch
import tkinter as tk
from tkinter import ttk

from ribbon_studio.models.ribbon_node import RibbonNode, MACRO_CONTROL_TYPES, macro_attr_key
from ribbon_studio.core.vba_com import (
    VbaModuleInfo,
    VbaProcedureInfo,
    VbaProjectSnapshot,
)
from ribbon_studio.ui.main_window import RibbonDesignerStudio, _MACRO_COL, _ACTIONS_COL
from ribbon_studio.ui.dialogs import SmartMacroFlyout


class TestSmartMacroWorkflow(unittest.TestCase):
    def setUp(self):
        self.studio = RibbonDesignerStudio()
        self.studio.withdraw()

    def tearDown(self):
        try:
            self.studio.destroy()
        except Exception:
            pass

    def test_treeview_columns_and_layout(self):
        cols = self.studio.tree.cget("columns")
        self.assertEqual(list(cols), [_ACTIONS_COL])

        col_actions = self.studio.tree.column(_ACTIONS_COL)
        self.assertEqual(col_actions["width"], 32)
        self.assertEqual(col_actions["minwidth"], 30)
        self.assertEqual(col_actions["anchor"], "center")

    def test_macro_cell_text_for_nodes(self):
        tab = RibbonNode("tab", "tab_1", label="Home")
        grp = RibbonNode("group", "grp_1", label="Tools")
        btn = RibbonNode("button", "btn_run", label="Run Process")
        btn_mso = RibbonNode("button", "btn_save")
        btn_mso.attributes["idMso"] = "FileSave"

        # Tab & Group return empty
        self.assertEqual(self.studio._macro_cell_text_for(tab), "")
        self.assertEqual(self.studio._macro_cell_text_for(grp), "")

        # Built-in control with no custom macro returns empty
        self.assertEqual(self.studio._macro_cell_text_for(btn_mso), "")

        # Custom button without macro returns prompt label
        self.assertEqual(self.studio._macro_cell_text_for(btn), "—")

        # Custom button with macro but no snapshot loaded
        btn.attributes["onAction"] = "RunReport"
        self.assertEqual(self.studio._macro_cell_text_for(btn), "⚡ RunReport")

    def test_macro_cell_text_with_vba_snapshot(self):
        # Create a mock snapshot with 2 modules
        proc_compat = VbaProcedureInfo(
            name="RunReport",
            module_name="Module1",
            module_type=1,
            kind="Sub",
            visibility="Public",
            params="control As IRibbonControl",
            start_line=1,
            end_line=5,
            code_snippet="Sub RunReport(control As IRibbonControl)\nEnd Sub",
            decl_end_line=1,
        )
        proc_needs_update = VbaProcedureInfo(
            name="OldSub",
            module_name="Module1",
            module_type=1,
            kind="Sub",
            visibility="Public",
            params="",
            start_line=7,
            end_line=10,
            code_snippet="Sub OldSub()\nEnd Sub",
            decl_end_line=7,
        )
        mod = VbaModuleInfo(
            name="Module1",
            module_type=1,
            procedures=[proc_compat, proc_needs_update],
            source_code="Sub RunReport(control As IRibbonControl)\nEnd Sub\n\nSub OldSub()\nEnd Sub\n",
        )
        snap = VbaProjectSnapshot(file_path="C:/dummy/test.xlsm", host_app="excel", modules=[mod])

        with patch.object(self.studio, "_get_cached_vba_snapshot_for_active_file", return_value=snap):
            btn1 = RibbonNode("button", "btn_1")
            btn1.attributes["onAction"] = "RunReport"
            self.assertEqual(self.studio._macro_cell_text_for(btn1), "✔ RunReport")
            self.assertEqual(self.studio._macro_icon_for(btn1), "macro_ok")

            btn2 = RibbonNode("button", "btn_2")
            btn2.attributes["onAction"] = "OldSub"
            self.assertEqual(self.studio._macro_cell_text_for(btn2), "⚠ OldSub")
            self.assertEqual(self.studio._macro_icon_for(btn2), "macro_warn")

            btn3 = RibbonNode("button", "btn_3")
            btn3.attributes["onAction"] = "NonExistentSub"
            self.assertEqual(self.studio._macro_cell_text_for(btn3), "✕ NonExistentSub")
            self.assertEqual(self.studio._macro_icon_for(btn3), "macro_err")

    def test_treeview_rendering_and_assign_macro(self):
        tab = RibbonNode("tab", "tab_custom", label="My Custom Tab")
        grp = RibbonNode("group", "grp_tools", label="Actions")
        btn = RibbonNode("button", "btn_do", label="Execute")
        tab.add_child(grp)
        grp.add_child(btn)
        self.studio.ribbon_model = RibbonNode("root", "customUI")
        self.studio.ribbon_model.add_child(tab)

        self.studio.refresh_tree_view()

        item_id = self.studio._item_map[btn]
        text_before = self.studio.tree.item(item_id, "text")
        self.assertIn("Button: Execute", text_before)
        self.assertNotIn("\n", text_before)

        # Assign macro
        self.studio.assign_macro(btn, "OnExecuteAction")
        self.assertEqual(btn.attributes.get("onAction"), "OnExecuteAction")

        # Clear macro
        self.studio.assign_macro(btn, "")
        self.assertNotIn("onAction", btn.attributes)

    def test_smart_macro_flyout_creation(self):
        btn = RibbonNode("button", "btn_test", label="Test Btn")
        tab = RibbonNode("tab", "tab_1")
        grp = RibbonNode("group", "grp_1")
        tab.add_child(grp)
        grp.add_child(btn)
        self.studio.ribbon_model = RibbonNode("root", "customUI")
        self.studio.ribbon_model.add_child(tab)
        self.studio.refresh_tree_view()
        item_id = self.studio._item_map[btn]

        flyout = SmartMacroFlyout(self.studio, item_id=item_id, node=btn)
        try:
            self.assertTrue(flyout.winfo_exists())
            self.assertEqual(flyout.title(), "Smart Macro Linker")
            self.assertEqual(flyout.btn_assign.cget("text"), "Link Macro")
            self.assertGreaterEqual(flyout._flyout_width, 750)
            self.assertGreaterEqual(flyout._flyout_height, 500)
            self.assertIsInstance(flyout.tree_procs, ttk.Treeview)
            self.assertIn("macro_ok", flyout._icons)
            self.assertIn("macro_warn", flyout._icons)
            self.assertIn("macro_err", flyout._icons)
        finally:
            flyout.destroy()

    def test_xml_editor_context_menu_bindings(self):
        # Verify XML Editor pane has context menu bindings
        xml_pane = self.studio.xml_pane
        bindings = xml_pane.txt_xml.bind()
        self.assertIn("<Button-3>", bindings)
        self.assertIn("<Shift-Key-F10>", bindings)

        # Mock tk_popup to inspect menu items generated on right-click
        with patch.object(tk.Menu, "tk_popup") as mock_popup:
            fake_event = MagicMock()
            fake_event.x_root = 100
            fake_event.y_root = 100
            xml_pane._show_context_menu(fake_event)
            mock_popup.assert_called_once_with(100, 100)

    def test_macro_actions_menu_and_ellipsis_routing(self):
        from ribbon_studio.ui.context_menu import (
            show_macro_actions_menu,
            show_tree_context_menu,
        )

        tab = RibbonNode("tab", "tab_1")
        grp = RibbonNode("group", "grp_1")
        btn = RibbonNode("button", "btn_1", label="Action Button")
        tab.add_child(grp)
        grp.add_child(btn)
        self.studio.ribbon_model = RibbonNode("root", "customUI")
        self.studio.ribbon_model.add_child(tab)
        self.studio.refresh_tree_view()

        btn_item_id = self.studio._item_map[btn]
        grp_item_id = self.studio._item_map[grp]

        # 1. Clicking ⋯ on control row opens show_tree_context_menu
        with patch("ribbon_studio.ui.main_window.show_tree_context_menu") as mock_tree_menu:
            self.studio._open_row_menu(btn_item_id, 150, 200)
            mock_tree_menu.assert_called_once()

        # 2. Clicking ⋯ on group row opens show_tree_context_menu
        with patch("ribbon_studio.ui.main_window.show_tree_context_menu") as mock_tree_menu:
            self.studio._open_row_menu(grp_item_id, 150, 200)
            mock_tree_menu.assert_called_once()

        # 3. Clicking on tree column #0 returns None (row selection works normally)
        self.assertIsNone(self.studio._tree_hover_target_at(50, 10, btn_item_id))
        fake_click_event = MagicMock()
        fake_click_event.x = 50
        fake_click_event.y = 10
        with patch.object(self.studio.tree, "identify_column", return_value="#0"), \
             patch.object(self.studio.tree, "identify_row", return_value=btn_item_id):
            result = self.studio._on_tree_click(fake_click_event)
            self.assertIsNone(result)

        # 4. show_macro_actions_menu popups with dedicated macro options
        created_menus = []
        orig_make = tk.Menu
        with patch.object(tk.Menu, "tk_popup") as mock_popup:
            show_macro_actions_menu(self.studio, btn_item_id, btn, 120, 180)
            mock_popup.assert_called_once_with(120, 180)
            active_menu = self.studio._active_ctx_menu
            labels = [active_menu.entrycget(i, "label") for i in range(active_menu.index("end") + 1)
                      if active_menu.type(i) == "command"]
            self.assertIn("Smart Macro Linker...", labels)
            self.assertIn("Generate Callback Stub...", labels)
            self.assertIn("Enter Macro Name...", labels)

        # 5. Right-click context menu on control row has cascading Macro menu
        with patch.object(tk.Menu, "tk_popup") as mock_popup:
            fake_rc_event = MagicMock()
            fake_rc_event.y = 10
            fake_rc_event.x_root = 100
            fake_rc_event.y_root = 100
            with patch.object(self.studio.tree, "identify_row", return_value=btn_item_id):
                show_tree_context_menu(self.studio, fake_rc_event)
                mock_popup.assert_called_once_with(100, 100)
                tree_ctx = self.studio._active_ctx_menu
                cascades = [tree_ctx.entrycget(i, "label") for i in range(tree_ctx.index("end") + 1)
                            if tree_ctx.type(i) == "cascade"]
                self.assertTrue(any("Macro" in c for c in cascades))

    def test_macro_sub_info_formatting_and_colors(self):
        tab = RibbonNode("tab", "tab_1", label="Home")
        grp = RibbonNode("group", "grp_1", label="Tools")
        btn = RibbonNode("button", "btn_1", label="Action 1")
        btn_mso = RibbonNode("button", "btn_save")
        btn_mso.attributes["idMso"] = "FileSave"

        # Containers and built-in controls without custom macros return None
        self.assertIsNone(self.studio._macro_sub_info_for(tab))
        self.assertIsNone(self.studio._macro_sub_info_for(grp))
        self.assertIsNone(self.studio._macro_sub_info_for(btn_mso))

        # Unassigned control
        text, color = self.studio._macro_sub_info_for(btn)
        self.assertEqual(text, "↳ — (not assigned)")
        self.assertEqual(color, "#64748b")

        # Assigned control without snapshot (lightning bolt)
        btn.attributes["onAction"] = "Module1.CustomMacro"
        text, color = self.studio._macro_sub_info_for(btn)
        self.assertEqual(text, "↳ ⚡ Module1.CustomMacro")
        self.assertEqual(color, "#0284c7")

        # Mock snapshots
        with patch.object(self.studio, "_macro_cell_text_for", return_value="✔ Module1.Compatible"):
            text, color = self.studio._macro_sub_info_for(btn)
            self.assertEqual(text, "↳ ✔ Module1.Compatible")
            self.assertEqual(color, "#16a34a")

        with patch.object(self.studio, "_macro_cell_text_for", return_value="⚠ Module1.NeedsUpdate"):
            text, color = self.studio._macro_sub_info_for(btn)
            self.assertEqual(text, "↳ ⚠ Module1.NeedsUpdate")
            self.assertEqual(color, "#d97706")

        with patch.object(self.studio, "_macro_cell_text_for", return_value="✕ MissingSub"):
            text, color = self.studio._macro_sub_info_for(btn)
            self.assertEqual(text, "↳ ✕ MissingSub")
            self.assertEqual(color, "#dc2626")

    def test_overlay_sub_labels_pool_and_interactions(self):
        self.studio.deiconify()
        self.studio.update()

        tab = RibbonNode("tab", "tab_1", label="Home")
        grp = RibbonNode("group", "grp_1", label="Tools")
        btn = RibbonNode("button", "btn_exec", label="Run All")
        tab.add_child(grp)
        grp.add_child(btn)
        self.studio.ribbon_model = RibbonNode("root", "customUI")
        self.studio.ribbon_model.add_child(tab)

        self.studio.refresh_tree_view()
        self.studio.update()

        item_id = self.studio._item_map[btn]
        text = self.studio.tree.item(item_id, "text")
        self.assertIn("Button: Run All", text)
        self.assertNotIn("\n", text)
        # Single-line tree mode keeps overlay labels hidden
        for lbl in getattr(self.studio, "_macro_sub_label_pool", []):
            self.assertFalse(lbl.winfo_ismapped())


if __name__ == "__main__":
    unittest.main()
