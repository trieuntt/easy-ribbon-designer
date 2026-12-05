import unittest
import tkinter as tk

from ribbon_studio.core import build_ribbon_preview, model_to_xml
from ribbon_studio.core.ribbon_preview import PvRibbon
from ribbon_studio.models import RibbonNode
from ribbon_studio.ui import code_panes, preview_pane
from ribbon_studio.ui.icons import UIIconVault
import ribbon_studio.ui as studio_ui


class TestPureVbaCodeSurface(unittest.TestCase):
    def test_xml_editor_pane_removed(self) -> None:
        self.assertFalse(hasattr(code_panes, "XmlEditorPane"))
        self.assertFalse(hasattr(studio_ui, "XmlEditorPane"))

    def test_vba_code_surface_highlights_and_destroys_cleanly(self) -> None:
        root = tk.Tk()
        root.withdraw()
        try:
            frame = tk.Frame(root)
            frame.pack(fill="both", expand=True)
            txt, gutter, hl = code_panes.build_code_editor_surface(
                frame, "vba", readonly=False, height=8
            )
            txt.insert("1.0", "Public Sub RunReport(control As IRibbonControl)\n    ' comment\nEnd Sub\n")
            hl.highlight()
            root.update_idletasks()
            self.assertTrue(txt.tag_ranges("vba_keyword"))
            self.assertTrue(txt.tag_ranges("vba_proc"))
            self.assertTrue(txt.tag_ranges("vba_type"))
            self.assertTrue(txt.tag_ranges("vba_comment"))
            self.assertNotIn("xml_tag", txt.tag_names())
        finally:
            root.destroy()


class TestInteractiveRibbonCanvas(unittest.TestCase):
    def _make_root_and_icons(self):
        root = tk.Tk()
        root.withdraw()
        icons = UIIconVault.get_photos(16)
        return root, icons

    def test_live_preview_dialog_removed(self) -> None:
        self.assertFalse(hasattr(preview_pane, "LivePreviewDialog"))
        self.assertFalse(hasattr(studio_ui, "LivePreviewDialog"))

    def test_no_document_shows_hero_open_state(self) -> None:
        root, icons = self._make_root_and_icons()
        opened = []
        recent_clicked = []
        try:
            pane = preview_pane.LivePreviewPane(
                root,
                ui_icons=icons,
                on_select_key=lambda _t, _k: None,
                on_open_file=lambda: opened.append(True),
                on_open_recent=lambda p: recent_clicked.append(p),
            )
            pane.pack(fill="both", expand=True)
            pane.update_preview(
                PvRibbon(),
                {},
                host_label="Excel",
                has_document=False,
                recent_files=[r"C:\Temp\Book1.xlsm"],
            )
            root.update_idletasks()
            self.assertEqual(pane.current_view_mode(), "hero")
            pane._hero_open_btn.invoke()
            self.assertEqual(opened, [True])
        finally:
            root.destroy()

    def test_empty_document_shows_onboarding_cards(self) -> None:
        root, icons = self._make_root_and_icons()
        actions = []
        try:
            pane = preview_pane.LivePreviewPane(
                root,
                ui_icons=icons,
                on_select_key=lambda _t, _k: None,
                on_add_tab=lambda: actions.append("tab"),
                on_add_builtin_group=lambda: actions.append("builtin_group"),
                on_apply_template=lambda k: actions.append(f"tpl:{k}"),
            )
            pane.pack(fill="both", expand=True)
            pane.update_preview(PvRibbon(), {}, host_label="Excel", has_document=True)
            root.update_idletasks()
            self.assertEqual(pane.current_view_mode(), "onboarding")
            pane.trigger_onboarding_action("new_tab")
            pane.trigger_onboarding_action("builtin_group")
            pane.trigger_onboarding_action("template")
            self.assertEqual(actions[:2], ["tab", "builtin_group"])
            self.assertTrue(actions[2].startswith("tpl:"))
        finally:
            root.destroy()

    def test_active_ribbon_selection_and_inline_ghost_actions(self) -> None:
        root, icons = self._make_root_and_icons()
        selected = []
        added = []
        try:
            model = RibbonNode("root", "customUI")
            tab = RibbonNode("tab", "tab_Tools", "My Tools")
            grp = RibbonNode("group", "grp_Main", "Main Actions")
            btn = RibbonNode("button", "btn_Run", "Run Report")
            btn.attributes["size"] = "large"
            grp.add_child(btn)
            tab.add_child(grp)
            model.add_child(tab)
            pv = build_ribbon_preview(model_to_xml(model), host="excel")

            pane = preview_pane.LivePreviewPane(
                root,
                ui_icons=icons,
                on_select_key=lambda t, k: selected.append((t, k)),
                on_add_tab=lambda: added.append("tab"),
                on_add_group=lambda tid: added.append(f"group:{tid}"),
                on_add_control=lambda gid: added.append(f"ctrl:{gid}"),
            )
            pane.pack(fill="both", expand=True)
            pane.update_preview(
                pv,
                {},
                host_label="Excel",
                has_document=True,
                selected_key="btn_Run",
                preserved_tags=["<qat>", "<backstage>"],
            )
            root.update_idletasks()

            self.assertEqual(pane.current_view_mode(), "ribbon")
            self.assertEqual(pane.selected_key(), "btn_Run")
            self.assertIn("<qat>", pane.preserved_badge_text())
            self.assertIn("<backstage>", pane.preserved_badge_text())

            pane.trigger_inline_add_tab()
            pane.trigger_inline_add_group()
            pane.trigger_inline_add_control("grp_Main")
            self.assertEqual(added, ["tab", "group:tab_Tools", "ctrl:grp_Main"])
        finally:
            root.destroy()


class _FakeStudioForTask4:
    def __init__(self, root: tk.Tk):
        import types

        self.root = root
        self.output_path = r"C:\Temp\Sales.xlsm"
        self.work_copy = types.SimpleNamespace(source_path=self.output_path, path=self.output_path)
        self._xml_namespace = "http://schemas.microsoft.com/office/2009/07/customui"
        self._xml_part_label = "customUI14.xml"
        self.custom_icons: dict[str, bytes] = {}
        self.vba_snapshot = None
        self.ribbon_model = RibbonNode("root", "customUI")
        self.selected_node: RibbonNode | None = None
        self.ui_icons = UIIconVault.get_photos(16)
        self.tree_icons = UIIconVault.get_photos(16)
        self.calls: list[tuple] = []

    def _office_host(self) -> str:
        return "excel"

    def apply_node_label(self, node: RibbonNode, val: str) -> bool:
        node.label = val
        self.calls.append(("label", node.node_id, val))
        return True

    def apply_node_attr(self, node: RibbonNode, key: str, val: str) -> bool:
        if val:
            node.attributes[key] = val
        else:
            node.attributes.pop(key, None)
        self.calls.append(("attr", node.node_id, key, val))
        return True

    def apply_node_id(self, node: RibbonNode, val: str) -> bool:
        node.node_id = val
        self.calls.append(("id", val))
        return True

    def apply_node_macro(self, node: RibbonNode, val: str) -> bool:
        node.attributes["onAction"] = val
        self.calls.append(("macro", node.node_id, val))
        return True

    def apply_node_dynamic_callback(self, node: RibbonNode, attr: str, val: str, show_stub: bool = False) -> bool:
        node.attributes[attr] = val
        return True

    def apply_node_icon_mso(self, node: RibbonNode, val: str) -> bool:
        node.attributes["imageMso"] = val
        node.attributes.pop("image", None)
        return True

    def apply_node_custom_image(self, node: RibbonNode, val: str) -> bool:
        node.attributes["image"] = val
        node.attributes.pop("imageMso", None)
        return True

    def clear_node_icon(self, node: RibbonNode) -> bool:
        node.attributes.pop("imageMso", None)
        node.attributes.pop("image", None)
        return True

    def apply_node_position(self, node: RibbonNode, attr, target: str) -> bool:
        return True

    def builtin_tabs(self):
        return [("TabHome", "Home", [])]

    def builtin_groups_of(self, tab):
        return []

    def select_node_in_tree(self, node: RibbonNode) -> None:
        self.selected_node = node

    def on_ctx_open_icon_picker(self) -> None:
        self.calls.append(("icon_picker",))

    def on_open_custom_icons(self) -> None:
        self.calls.append(("custom_icons",))

    def open_macro_manager(self, node=None) -> None:
        self.calls.append(("macro_tab", node.node_id if node else None))

    def on_move_up(self) -> None:
        self.calls.append(("move_up",))

    def on_move_down(self) -> None:
        self.calls.append(("move_down",))

    def on_duplicate_node(self) -> None:
        self.calls.append(("duplicate",))

    def on_ctx_delete(self) -> None:
        self.calls.append(("delete",))

    def on_add_tab(self, after=None) -> None:
        self.calls.append(("add_tab",))

    def on_add_group(self) -> None:
        self.calls.append(("add_group",))

    def on_add_button(self) -> None:
        self.calls.append(("add_button",))

    def on_export_xml_file(self) -> bool:
        self.calls.append(("export_xml",))
        return True

    def notify_model_changed(self, *_args, **_kwargs) -> None:
        pass


class TestExplorerAndVisualInspector(unittest.TestCase):
    def test_explorer_filter_narrows_tree_and_restores_on_clear(self) -> None:
        from ribbon_studio.ui.explorer_pane import ExplorerPane

        root = tk.Tk()
        root.withdraw()
        try:
            studio = _FakeStudioForTask4(root)
            tab1 = RibbonNode("tab", "tab_Ops", "Operations")
            grp1 = RibbonNode("group", "grp_Rep", "Reports")
            b1 = RibbonNode("button", "btn_Export", "Export PDF")
            b2 = RibbonNode("button", "btn_Refresh", "Refresh Data")
            grp1.add_child(b1)
            grp1.add_child(b2)
            tab1.add_child(grp1)
            studio.ribbon_model.add_child(tab1)

            pane = ExplorerPane(root, studio=studio)
            pane.pack(fill="both", expand=True)
            pane.refresh()
            root.update_idletasks()
            self.assertEqual(len(pane.visible_nodes()), 4)  # tab + group + 2 buttons

            pane.set_filter("Export")
            root.update_idletasks()
            visible_ids = {n.node_id for n in pane.visible_nodes()}
            self.assertIn("btn_Export", visible_ids)
            self.assertNotIn("btn_Refresh", visible_ids)

            pane.clear_filter()
            root.update_idletasks()
            self.assertEqual(len(pane.visible_nodes()), 4)
        finally:
            root.destroy()

    def test_inspector_shows_breadcrumb_size_toggle_and_collapsible_advanced(self) -> None:
        from ribbon_studio.ui.properties_inspector import PropertiesInspector

        root = tk.Tk()
        root.withdraw()
        try:
            studio = _FakeStudioForTask4(root)
            tab = RibbonNode("tab", "tab_Tools", "My Tools")
            grp = RibbonNode("group", "grp_Main", "Main Actions")
            btn = RibbonNode("button", "btn_Run", "Run Report")
            btn.attributes["size"] = "large"
            btn.attributes["imageMso"] = "HappyFace"
            grp.add_child(btn)
            tab.add_child(grp)
            studio.ribbon_model.add_child(tab)
            studio.selected_node = btn

            inspector = PropertiesInspector(root, studio=studio)
            inspector.pack(fill="both", expand=True)
            root.update_idletasks()

            self.assertIn("My Tools", inspector.breadcrumb_text())
            self.assertIn("Main Actions", inspector.breadcrumb_text())
            self.assertFalse(inspector.is_advanced_expanded())

            inspector.set_size_value("normal")
            self.assertEqual(btn.attributes.get("size"), "normal")

            inspector.set_advanced_expanded(True)
            root.update_idletasks()
            self.assertTrue(inspector.is_advanced_expanded())
        finally:
            root.destroy()

    def test_context_menu_has_no_jump_to_xml(self) -> None:
        import inspect
        from ribbon_studio.ui import context_menu

        src = inspect.getsource(context_menu)
        self.assertNotIn("Jump to Line in XML Editor", src)
        self.assertNotIn("txt_xml", src)
        self.assertNotIn("on_ctx_jump_to_xml", src)


class TestEmbeddedMacroManagerPane(unittest.TestCase):
    def test_macro_pane_embeds_in_frame_and_syncs_selected_node(self) -> None:
        from ribbon_studio.core.vba_com import VbaModuleInfo, VbaProjectSnapshot, parse_vba_procedures
        from ribbon_studio.ui.macro_manager import MacroManagerPane

        root = tk.Tk()
        root.withdraw()
        try:
            studio = _FakeStudioForTask4(root)
            tab = RibbonNode("tab", "tab_1", "Tools")
            grp = RibbonNode("group", "grp_1", "Main")
            b1 = RibbonNode("button", "btn_Run", "Run")
            b1.attributes["onAction"] = "RunReport"
            b2 = RibbonNode("button", "btn_Export", "Export")
            b2.attributes["onAction"] = "MissingSub"
            grp.add_child(b1)
            grp.add_child(b2)
            tab.add_child(grp)
            studio.ribbon_model.add_child(tab)

            code = "Public Sub RunReport(control As IRibbonControl)\nEnd Sub\n"
            procs = parse_vba_procedures(code, module_name="modMain")
            mod = VbaModuleInfo(
                name="modMain",
                module_type=1,
                source_code=code,
                procedures=procs,
            )
            snap = VbaProjectSnapshot(
                file_path=studio.output_path,
                host_app="Excel",
                modules=[mod],
            )
            studio.vba_snapshot = snap
            studio._get_cached_vba_snapshot_for_active_file = lambda: snap
            studio.assign_macro = lambda node, name: node.attributes.__setitem__("onAction", name)

            host_frame = tk.Frame(root)
            host_frame.pack(fill="both", expand=True)
            pane = MacroManagerPane(host_frame, studio=studio)
            pane.pack(fill="both", expand=True)
            pane.refresh(select=b1)
            root.update_idletasks()

            self.assertFalse(pane.is_writing_vba())
            self.assertEqual(pane._node, b1)
            badge_text, badge_level = pane.badge_summary()
            self.assertEqual(badge_text, "1/2")
            self.assertEqual(badge_level, "warning")
        finally:
            root.destroy()


class TestIconsPaneAndWorkspaceTabs(unittest.TestCase):
    def test_workspace_tabs_switches_and_calls_before_switch_hook(self) -> None:
        from ribbon_studio.ui.workspace_tabs import WorkspaceTabsPane

        root = tk.Tk()
        root.withdraw()
        flushed = []
        try:
            tabs = WorkspaceTabsPane(root, on_before_switch=lambda: flushed.append(True))
            tabs.pack(fill="both", expand=True)
            f1 = tk.Frame(tabs.content_area)
            f2 = tk.Frame(tabs.content_area)
            f3 = tk.Frame(tabs.content_area)
            tabs.add_tab("properties", "Properties", f1)
            tabs.add_tab("vba", "VBA Macros", f2)
            tabs.add_tab("icons", "Icons", f3)
            root.update_idletasks()

            self.assertEqual(tabs.active_tab(), "properties")
            tabs.select_tab("vba")
            root.update_idletasks()
            self.assertEqual(tabs.active_tab(), "vba")
            self.assertEqual(len(flushed), 1)

            tabs.set_badge("vba", "3/4", "warning")
            self.assertEqual(tabs.badge_text("vba"), "3/4")
        finally:
            root.destroy()

    def test_icons_pane_displays_custom_pngs_and_tracks_usage(self) -> None:
        import io
        from PIL import Image
        from ribbon_studio.ui.icons_pane import CustomIconsPane

        root = tk.Tk()
        root.withdraw()
        try:
            studio = _FakeStudioForTask4(root)
            tab = RibbonNode("tab", "tab_1", "Tools")
            grp = RibbonNode("group", "grp_1", "Main")
            b1 = RibbonNode("button", "btn_1", "Logo Action")
            b1.attributes["image"] = "brand_logo"
            grp.add_child(b1)
            tab.add_child(grp)
            studio.ribbon_model.add_child(tab)
            studio.selected_node = b1

            buf = io.BytesIO()
            Image.new("RGBA", (32, 32), (3, 105, 161, 255)).save(buf, format="PNG")
            studio.custom_icons["brand_logo"] = buf.getvalue()

            pane = CustomIconsPane(root, studio=studio)
            pane.pack(fill="both", expand=True)
            pane.refresh()
            root.update_idletasks()

            self.assertEqual(pane.icon_count(), 1)
            self.assertEqual(pane.usage_count("brand_logo"), 1)
        finally:
            root.destroy()


def _create_temp_xlsm(path: str, customui_xml: str | None = None) -> None:
    import zipfile

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" '
            'ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>'
            "</Types>",
        )
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/>'
            "</Relationships>",
        )
        zf.writestr("xl/workbook.xml", "<workbook/>")
        zf.writestr("xl/vbaProject.bin", b"FAKEVBA")
    if customui_xml:
        import tempfile as _tf
        from ribbon_studio.core import inject_office_package

        tmp = path + ".seed"
        inject_office_package(path, tmp, customui_xml)
        import os

        os.replace(tmp, path)


class TestPureGuiStudioEndToEnd(unittest.TestCase):
    def _make_studio(self):
        from ribbon_studio.ui.main_window import RibbonDesignerStudio

        app = RibbonDesignerStudio()
        app.withdraw()
        app.update_idletasks()
        return app

    def test_studio_has_no_xml_editor_or_xml_menu(self) -> None:
        app = self._make_studio()
        try:
            self.assertFalse(hasattr(app, "xml_pane"))
            self.assertFalse(hasattr(app, "txt_xml"))
            self.assertNotIn("XML", app._menus)
            self.assertEqual(app.workspace_tabs.active_tab(), "properties")
            self.assertEqual(app.ribbon_canvas.current_view_mode(), "hero")
        finally:
            app.destroy()

    def test_open_edit_undo_redo_and_save_roundtrip_with_preserved_blocks(self) -> None:
        import os
        import tempfile
        from unittest.mock import patch
        from ribbon_studio.constants import OFFICE_2010_NS
        from ribbon_studio.core import read_office_package

        seed_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}">'
            "<ribbon>"
            '<qat><sharedControls><button idMso="FileSave"/></sharedControls></qat>'
            '<tabs><tab id="tab_Tools" label="My Tools">'
            '<group id="grp_Main" label="Main">'
            '<button id="btn_Run" label="Run Old" size="large" onAction="RunMacro"/>'
            "</group></tab></tabs>"
            "</ribbon></customUI>"
        )
        with tempfile.TemporaryDirectory() as td:
            xlsm = os.path.join(td, "Sales.xlsm")
            _create_temp_xlsm(xlsm, seed_xml)
            app = self._make_studio()
            try:
                with patch("ribbon_studio.ui.main_window.messagebox.showinfo"), patch(
                    "ribbon_studio.ui.main_window.messagebox.askyesno", return_value=True
                ):
                    app.load_office_file(xlsm)
                    app.update_idletasks()

                    self.assertFalse(app.is_dirty())
                    self.assertEqual(app.ribbon_canvas.current_view_mode(), "ribbon")
                    self.assertIn("<qat>", app.ribbon_canvas.preserved_badge_text())

                    # Select button from Ribbon Canvas and edit visually
                    app.select_node_by_key("button", "btn_Run")
                    self.assertIsNotNone(app.selected_node)
                    self.assertEqual(app.selected_node.node_id, "btn_Run")

                    app.apply_node_label(app.selected_node, "Run New")
                    app.apply_node_attr(app.selected_node, "size", "normal")
                    self.assertTrue(app.is_dirty())

                    # Pure-model Undo & Redo preserve QAT and restore state cleanly
                    self.assertTrue(app.on_tree_undo())
                    btn = app.ribbon_model.children[0].children[0].children[0]
                    self.assertEqual(btn.attributes.get("size"), "large")
                    self.assertEqual(app.ribbon_model.active_preserved_tags(), ["<qat>"])

                    self.assertTrue(app.on_tree_redo())
                    btn = app.ribbon_model.children[0].children[0].children[0]
                    self.assertEqual(btn.label, "Run New")
                    self.assertEqual(btn.attributes.get("size"), "normal")

                    # Save and verify round-trip in saved .xlsm
                    self.assertTrue(app.on_save())
                    self.assertFalse(app.is_dirty())

                saved = read_office_package(xlsm)
                self.assertIn('label="Run New"', saved.xml_content)
                self.assertIn('size="normal"', saved.xml_content)
                self.assertIn("<qat>", saved.xml_content)
                work_path = app.work_copy.path if app.work_copy else ""
            finally:
                app.destroy()
            if work_path:
                self.assertFalse(os.path.exists(work_path))

    def test_import_malformed_xml_preserves_existing_model(self) -> None:
        from unittest.mock import patch

        app = self._make_studio()
        try:
            tab = RibbonNode("tab", "tab_Keep", "Keep Me")
            app.ribbon_model.add_child(tab)
            with patch("ribbon_studio.ui.main_window.messagebox.showerror"):
                ok = app._apply_imported_xml("<customUI><broken")
            self.assertFalse(ok)
            self.assertEqual(len(app.ribbon_model.children), 1)
            self.assertEqual(app.ribbon_model.children[0].node_id, "tab_Keep")
        finally:
            app.destroy()

    def test_export_and_copy_xml_generate_valid_customui(self) -> None:
        app = self._make_studio()
        try:
            tab = RibbonNode("tab", "tab_Tools", "My Tools")
            grp = RibbonNode("group", "grp_Main", "Main")
            btn = RibbonNode("button", "btn_Export", "Export")
            grp.add_child(btn)
            tab.add_child(grp)
            app.ribbon_model.add_child(tab)
            xml_text = app._serialize_current_xml()
            self.assertIn('id="btn_Export"', xml_text)
            self.assertIn('label="Export"', xml_text)
        finally:
            app.destroy()


class TestReviewRegressions(unittest.TestCase):
    def _make_studio(self):
        from ribbon_studio.ui.main_window import RibbonDesignerStudio

        app = RibbonDesignerStudio()
        app.withdraw()
        app.update_idletasks()
        return app

    def test_add_tab_group_control_rename_and_dropdown_dialogs_match_real_signatures(self) -> None:
        import os
        import tempfile
        from unittest.mock import patch
        from ribbon_studio.ui.dialogs import DropdownItemsDialog, NewNodeDialog

        with tempfile.TemporaryDirectory() as td:
            xlsm = os.path.join(td, "DialogCheck.xlsm")
            _create_temp_xlsm(xlsm)
            app = self._make_studio()
            try:
                app.load_office_file(xlsm)
                app.update_idletasks()

                # Patch wait_window so REAL NewNodeDialog / prompt_text_dialog / DropdownItemsDialog
                # are constructed with the exact arguments main_window passes, then confirmed cleanly.
                def _auto_confirm_new_node(dlg):
                    if isinstance(dlg, NewNodeDialog):
                        ent_label = dlg._entries[0]
                        ent_label.delete(0, tk.END)
                        ent_label.insert(0, "Alpha")
                        dlg._on_label_change()
                        dlg._on_confirm()
                    elif isinstance(dlg, DropdownItemsDialog):
                        dlg.destroy()
                    else:
                        # prompt_text_dialog Toplevel
                        dlg.destroy()

                with patch.object(app, "wait_window", side_effect=_auto_confirm_new_node):
                    app.on_add_tab()
                    self.assertEqual(len(app.ribbon_model.children), 1)
                    self.assertEqual(app.ribbon_model.children[0].label, "Alpha")

                    app.on_add_builtin_group()
                    self.assertEqual(len(app.ribbon_model.children), 2)
                    self.assertIn("idMso", app.ribbon_model.children[1].attributes)

                    app.on_add_group()
                    app.on_add_button()
                    app.on_add_dropdown()
                    app.on_ctx_rename()

                    dd = next(
                        n for n in app.explorer_pane.visible_nodes() if n.node_type == "dropDown"
                    )
                    app.select_node_in_tree(dd)
                    # Directly exercise DropdownItemsDialog with real on_update callback
                    called = []
                    orig_notify = app.notify_model_changed

                    def _spy_notify():
                        called.append(True)
                        orig_notify()

                    with patch.object(app, "notify_model_changed", side_effect=_spy_notify):
                        def _add_one_item(dlg):
                            with patch("ribbon_studio.ui.dialogs.prompt_text_dialog", return_value="Opt X"):
                                dlg.on_add_item()
                            dlg.destroy()

                        with patch.object(app, "wait_window", side_effect=_add_one_item):
                            app.on_ctx_manage_items()
                    self.assertTrue(called)
            finally:
                app.destroy()

    def test_macro_pane_rescan_and_clear_callbacks_and_in_place_macro_sync(self) -> None:
        from unittest.mock import patch
        from ribbon_studio.core.vba_com import VbaModuleInfo, VbaProjectSnapshot, parse_vba_procedures

        app = self._make_studio()
        try:
            self.assertTrue(hasattr(app, "on_macro_manager_rescan"))
            self.assertTrue(hasattr(app, "confirm_clear_macro"))

            tab = RibbonNode("tab", "tab_1", "Tools")
            grp = RibbonNode("group", "grp_1", "Main")
            btn = RibbonNode("button", "btn_1", "Run")
            grp.add_child(btn)
            tab.add_child(grp)
            app.ribbon_model.add_child(tab)

            code = "Public Sub RunNow(control As IRibbonControl)\nEnd Sub\n"
            mod = VbaModuleInfo("modMain", 1, source_code=code, procedures=parse_vba_procedures(code, "modMain"))
            app.vba_snapshot = VbaProjectSnapshot("C:/a.xlsm", "Excel", [mod])
            app.select_node_in_tree(btn)
            app.workspace_tabs.select_tab("vba")
            app.update_idletasks()
            self.assertEqual(app.macro_pane.cbo_sub.get(), "")

            # Edit macro in place on the SAME node via PropertiesInspector / studio
            app.apply_node_macro(btn, "RunNow")
            app.workspace_tabs.select_tab("vba")
            app.update_idletasks()
            self.assertEqual(app.macro_pane.cbo_sub.get(), "RunNow")

            with patch("ribbon_studio.ui.main_window.messagebox.askyesno", return_value=True):
                self.assertTrue(app.confirm_clear_macro(btn, parent=app.macro_pane))
        finally:
            app.destroy()

    def test_explorer_selection_does_not_snap_back_after_flushing_pending_edit(self) -> None:
        import os
        import tempfile
        from ribbon_studio.constants import OFFICE_2010_NS

        seed_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon><tabs>'
            '<tab id="tab_T" label="Tools"><group id="grp_M" label="Main">'
            '<button id="btn_1" label="First"/><button id="btn_2" label="Second"/>'
            "</group></tab></tabs></ribbon></customUI>"
        )
        with tempfile.TemporaryDirectory() as td:
            xlsm = os.path.join(td, "Flush.xlsm")
            _create_temp_xlsm(xlsm, seed_xml)
            app = self._make_studio()
            try:
                app.load_office_file(xlsm)
                app.update()
                btn1 = app._find_node_by_key("btn_1")
                btn2 = app._find_node_by_key("btn_2")
                app.select_node_in_tree(btn1)
                app.update()

                # Type a new label in the inspector Entry without pressing Enter
                entry_slot = app.properties_inspector._pools["entry"][0]
                ent = entry_slot["ent"]
                ent.delete(0, tk.END)
                ent.insert(0, "First Renamed")

                # Click btn2 in Explorer -> triggers _on_explorer_selection
                iid2 = app.explorer_pane._item_map[btn2]
                app.explorer_pane.tree.selection_set(iid2)
                app.update()

                self.assertEqual(btn1.label, "First Renamed")
                self.assertIs(app.selected_node, btn2)
                self.assertIs(app.properties_inspector._active_node, btn2)
            finally:
                app.destroy()

    def test_ribbon_canvas_scrollbar_not_crushed_and_qat_not_clipped(self) -> None:
        import os
        import tempfile
        from ribbon_studio.constants import OFFICE_2010_NS

        many_groups = "".join(
            f'<group id="grp_{i}" label="Group {i}">'
            f'<button id="btn_{i}a" label="Action {i} Alpha" size="large"/>'
            f'<button id="btn_{i}b" label="Action {i} Beta" size="large"/>'
            "</group>"
            for i in range(10)
        )
        seed_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon>'
            '<qat><sharedControls><button idMso="FileSave"/></sharedControls></qat>'
            f'<tabs><tab id="tab_T" label="Tools">{many_groups}</tab></tabs>'
            "</ribbon></customUI>"
        )
        with tempfile.TemporaryDirectory() as td:
            xlsm = os.path.join(td, "QatLayout.xlsm")
            _create_temp_xlsm(xlsm, seed_xml)
            app = self._make_studio()
            try:
                app.deiconify()
                app.load_office_file(xlsm)
                app.update()
                self.assertTrue(app.ribbon_canvas._sb_x.winfo_manager())
                self.assertGreaterEqual(app.ribbon_canvas._sb_x.winfo_height(), 10)
                self.assertGreaterEqual(
                    app.ribbon_canvas.preview_canvas.winfo_height(),
                    app.ribbon_canvas.preview_band.winfo_reqheight(),
                )
            finally:
                app.destroy()

    def test_undo_restores_deleted_icon_and_rename_icon_updates_references(self) -> None:
        import io
        import os
        import tempfile
        from unittest.mock import patch
        from PIL import Image
        from ribbon_studio.constants import OFFICE_2010_NS

        seed_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon><tabs>'
            '<tab id="tab_T" label="Tools"><group id="grp_M" label="Main">'
            '<button id="btn_1" label="Brand" image="logo_a"/>'
            "</group></tab></tabs></ribbon></customUI>"
        )
        with tempfile.TemporaryDirectory() as td:
            xlsm = os.path.join(td, "Icons.xlsm")
            _create_temp_xlsm(xlsm, seed_xml)
            app = self._make_studio()
            try:
                app.load_office_file(xlsm)
                buf = io.BytesIO()
                Image.new("RGBA", (32, 32), (3, 105, 161, 255)).save(buf, format="PNG")
                app.register_custom_icon("logo_a", buf.getvalue())
                app.notify_model_changed()

                self.assertTrue(app.icons_pane.rename_icon("logo_a", "logo_b"))
                self.assertIn("logo_b", app.custom_icons)
                self.assertNotIn("logo_a", app.custom_icons)
                btn = app._find_node_by_key("btn_1")
                self.assertEqual(btn.attributes.get("image"), "logo_b")

                app.icons_pane._select_icon("logo_b")
                with patch("ribbon_studio.ui.icons_pane.messagebox.askyesno", return_value=True):
                    app.icons_pane._on_delete_selected()
                self.assertNotIn("logo_b", app.custom_icons)
                self.assertNotIn("image", btn.attributes)

                self.assertTrue(app.on_tree_undo())
                self.assertIn("logo_b", app.custom_icons)
                btn_after = app._find_node_by_key("btn_1")
                self.assertEqual(btn_after.attributes.get("image"), "logo_b")
            finally:
                app.destroy()

    def test_invalid_node_id_rejected_and_no_doc_template_guarded(self) -> None:
        from unittest.mock import patch
        from ribbon_studio.core import validate_ribbon_model

        root = RibbonNode("root", "customUI")
        tab = RibbonNode("tab", "123 bad id", "Tools")
        root.add_child(tab)
        issues = validate_ribbon_model(root)
        self.assertTrue(any("[Invalid ID]" in m for m in issues), issues)

        app = self._make_studio()
        try:
            self.assertFalse(app.on_apply_template("business_tools"))
            self.assertEqual(len(app.ribbon_model.children), 0)
            with patch("ribbon_studio.ui.main_window.messagebox.showwarning"):
                self.assertFalse(app.apply_node_id(tab, "123 bad"))
        finally:
            app.destroy()

    def test_studio_button_icon_only_width_and_danger_subtle_variant(self) -> None:
        from ribbon_studio.ui.icons import UIIconVault
        from ribbon_studio.ui.widgets import create_studio_button

        root = tk.Tk()
        root.withdraw()
        try:
            photos = UIIconVault.get_photos(size=16, master=root)
            btn_icon = create_studio_button(
                root, "", icon=photos.get("move_up"), variant="chip", padx=6, pady=4
            )
            btn_icon.pack()
            btn_danger = create_studio_button(
                root, "Delete", icon=photos.get("delete"), variant="danger_subtle", padx=10, pady=4
            )
            btn_danger.pack()
            root.update_idletasks()
            self.assertGreaterEqual(btn_icon.winfo_reqwidth(), 24)
            self.assertEqual(btn_danger._variant, "danger_subtle")
            self.assertEqual(btn_danger._normal_fg, "#b91c1c")
        finally:
            root.destroy()

    def test_welcome_screen_swaps_to_studio_and_icon_cards_stay_compact(self) -> None:
        import io
        import os
        import tempfile
        from PIL import Image
        from ribbon_studio.constants import OFFICE_2010_NS

        seed_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon><tabs>'
            '<tab id="tab_T" label="Tools"><group id="grp_M" label="Main">'
            '<button id="btn_1" label="Brand" image="logo_a"/>'
            "</group></tab></tabs></ribbon></customUI>"
        )
        with tempfile.TemporaryDirectory() as td:
            xlsm = os.path.join(td, "WelcomeIcons.xlsm")
            _create_temp_xlsm(xlsm, seed_xml)
            app = self._make_studio()
            try:
                app.deiconify()
                app.update()
                # Before opening a document, minimal Welcome Screen is active
                self.assertTrue(app.welcome_frame.winfo_manager())
                self.assertFalse(app.studio_body.winfo_manager())

                app.load_office_file(xlsm)
                buf = io.BytesIO()
                Image.new("RGBA", (32, 32), (3, 105, 161, 255)).save(buf, format="PNG")
                app.register_custom_icon("logo_a", buf.getvalue())
                app.notify_model_changed()
                app.workspace_tabs.select_tab("icons")
                app.update()
                app.update_idletasks()

                # Studio body is active and welcome screen is hidden
                self.assertFalse(app.welcome_frame.winfo_manager())
                self.assertTrue(app.studio_body.winfo_manager())

                # Icon card must be compact (not stretched across the full pane)
                card = app.icons_pane._cards.get("logo_a")
                self.assertIsNotNone(card)
                self.assertLessEqual(card.winfo_width(), 200)
                self.assertGreaterEqual(card.winfo_width(), 120)
            finally:
                app.destroy()

    def test_properties_has_no_tree_action_buttons_and_more_menu_opens(self) -> None:
        import os
        import tempfile
        from ribbon_studio.constants import OFFICE_2010_NS

        seed_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon><tabs>'
            '<tab id="tab_T" label="Tools"><group id="grp_M" label="Main">'
            '<button id="btn_1" label="Run"/>'
            "</group></tab></tabs></ribbon></customUI>"
        )
        with tempfile.TemporaryDirectory() as td:
            xlsm = os.path.join(td, "MoreMenu.xlsm")
            _create_temp_xlsm(xlsm, seed_xml)
            app = self._make_studio()
            try:
                app.deiconify()
                app.load_office_file(xlsm)
                app.update()

                # Tree manipulation buttons removed from Properties Inspector header
                self.assertFalse(hasattr(app.properties_inspector, "_quick_actions"))

                # Clicking "+ More ▾" opens the standalone FlatPopupMenu without error
                app.explorer_pane._btn_add_more.invoke()
                app.update()
                menu = app.explorer_pane._more_menu
                self.assertIsNotNone(menu)
                self.assertTrue(menu.winfo_ismapped())
                labels = [e.get("label") for e in menu._entries if e.get("type") == "command"]
                self.assertIn("DropDown...", labels)
                self.assertIn("Separator", labels)

                # Clicking "+ More ▾" again toggles it closed and reuses the same instance
                app.explorer_pane._btn_add_more.invoke()
                app.update()
                self.assertFalse(menu.winfo_ismapped())
                self.assertIs(app.explorer_pane._more_menu, menu)
            finally:
                app.destroy()

    def test_native_tooltip_engine_singleton_style_and_pruned_sites(self) -> None:
        import os
        import tempfile
        import ribbon_studio.ui as ui_pkg
        import ribbon_studio.ui.widgets as widgets_mod
        from ribbon_studio.constants import OFFICE_2010_NS
        from ribbon_studio.ui.tooltip import _get_controller, hide_active_tooltip

        self.assertFalse(hasattr(widgets_mod, "SmartHoverTooltip"))
        self.assertFalse(hasattr(ui_pkg, "SmartHoverTooltip"))

        seed_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon><tabs>'
            '<tab id="tab_T" label="Tools"><group id="grp_M" label="Main">'
            '<button id="btn_1" label="Run Report" supertip="Generate monthly sales summary" onAction="RunReport"/>'
            '<button id="btn_2" label="Plain"/>'
            "</group></tab></tabs></ribbon></customUI>"
        )
        with tempfile.TemporaryDirectory() as td:
            xlsm = os.path.join(td, "TooltipCheck.xlsm")
            _create_temp_xlsm(xlsm, seed_xml)
            app = self._make_studio()
            try:
                app.deiconify()
                app.load_office_file(xlsm)
                app.update()

                # Unnecessary tooltips pruned from Explorer tree, footer, and Icons toolbar
                self.assertFalse(hasattr(app.explorer_pane, "hover_tooltip"))
                for btn in (
                    app.explorer_pane._btn_add_tab,
                    app.explorer_pane._btn_add_group,
                    app.explorer_pane._btn_add_btn,
                    app.explorer_pane._btn_add_more,
                    app.icons_pane._btn_import,
                    app.icons_pane._btn_assign,
                    app.icons_pane._btn_rename,
                    app.icons_pane._btn_delete,
                    app.macro_pane.btn_copy_code,
                ):
                    self.assertFalse(hasattr(btn, "_native_tooltip"))

                # CommandBar buttons keep compact Label + Shortcut native tooltips
                save_tip = getattr(app.btn_save, "_native_tooltip", None)
                self.assertIsNotNone(save_tip)
                save_tip.schedule("Save", shortcut="Ctrl+S", delay_ms=0, anchor=app.btn_save)
                app.update()

                ctrl = _get_controller(app)
                self.assertIsNotNone(ctrl)
                self.assertTrue(ctrl.is_visible())
                self.assertEqual(ctrl.current_text(), ("Save", "Ctrl+S", ""))
                first_win = ctrl._win
                self.assertLessEqual(first_win.winfo_reqheight(), 34)

                # Showing a second rich tooltip reuses the exact same singleton Toplevel
                app.ribbon_canvas._tooltip.schedule(
                    "Run Report",
                    detail="Generate monthly sales summary",
                    delay_ms=0,
                    x=200,
                    y=200,
                )
                app.update()
                self.assertIs(ctrl._win, first_win)
                self.assertEqual(
                    ctrl.current_text(),
                    ("Run Report", "", "Generate monthly sales summary"),
                )

                # Bare control with no supertip/macro produces no redundant tooltip
                from ribbon_studio.core.ribbon_preview import PvControl

                bare_ctrl = PvControl(
                    tag="button", key="btn_2", builtin=False, label="Plain", label_dynamic=False, attrs={}
                )
                self.assertEqual(app.ribbon_canvas._control_tip(bare_ctrl), "")

                hide_active_tooltip(app)
                app.update()
                self.assertFalse(ctrl.is_visible())
            finally:
                app.destroy()

    def test_popups_keep_main_window_active_on_win32_and_support_keyboard(self) -> None:
        import ctypes
        import os
        import tempfile
        from ribbon_studio.constants import OFFICE_2010_NS

        seed_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon><tabs>'
            '<tab id="tab_T" label="Tools"><group id="grp_M" label="Main">'
            '<button id="btn_1" label="Run"/>'
            "</group></tab></tabs></ribbon></customUI>"
        )
        with tempfile.TemporaryDirectory() as td:
            xlsm = os.path.join(td, "PopupActive.xlsm")
            _create_temp_xlsm(xlsm, seed_xml)
            app = self._make_studio()
            try:
                app.deiconify()
                app.load_office_file(xlsm)
                app.focus_force()
                app.update()

                main_hwnd = (
                    int(ctypes.windll.user32.GetAncestor(app.winfo_id(), 2))
                    if os.name == "nt"
                    else 0
                )

                # 1. Opening Menu Bar popup ("File") must NOT deactivate the Main Window
                menu_bar = getattr(app, "_flat_menu_bar")
                menu_bar.open_menu("File")
                app.update()
                file_menu = app._menus["File"]
                self.assertTrue(file_menu.winfo_ismapped())
                if os.name == "nt":
                    user32 = ctypes.windll.user32
                    pop_hwnd = int(user32.GetAncestor(file_menu.winfo_id(), 2))
                    self.assertTrue(bool(user32.GetWindowLongW(pop_hwnd, -20) & 0x08000000))
                    active = int(user32.GetActiveWindow())
                    if active:
                        self.assertEqual(active, main_hwnd)

                # Root-forwarded Escape closes the menu even while Main Window keeps focus
                file_menu._handle_popup_key("Down")
                self.assertIsNotNone(file_menu._hovered_idx)
                file_menu._handle_popup_key("Escape")
                app.update()
                self.assertFalse(file_menu.winfo_ismapped())

                # 2. Opening "+ More ▾" popup must NOT deactivate the Main Window
                app.explorer_pane._btn_add_more.invoke()
                app.update()
                more_menu = app.explorer_pane._more_menu
                self.assertIsNotNone(more_menu)
                self.assertTrue(more_menu.winfo_ismapped())
                if os.name == "nt":
                    user32 = ctypes.windll.user32
                    pop_hwnd = int(user32.GetAncestor(more_menu.winfo_id(), 2))
                    self.assertTrue(bool(user32.GetWindowLongW(pop_hwnd, -20) & 0x08000000))
                    active = int(user32.GetActiveWindow())
                    if active:
                        self.assertEqual(active, main_hwnd)

                more_menu._handle_popup_key("Escape")
                app.update()
                self.assertFalse(more_menu.winfo_ismapped())
            finally:
                app.destroy()

    def test_popup_focus_catcher_routes_keys_without_leaking_to_child(self) -> None:
        import os
        import tempfile
        from ribbon_studio.constants import OFFICE_2010_NS
        from ribbon_studio.ui.widgets import FlatSelector

        seed_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon><tabs>'
            '<tab id="tab_T" label="Tools"><group id="grp_M" label="Main">'
            '<button id="btn_1" label="Run"/>'
            "</group></tab></tabs></ribbon></customUI>"
        )
        with tempfile.TemporaryDirectory() as td:
            xlsm = os.path.join(td, "FocusCatcher.xlsm")
            _create_temp_xlsm(xlsm, seed_xml)
            app = self._make_studio()
            try:
                app.deiconify()
                app.load_office_file(xlsm)
                app.focus_force()
                app.update()

                # 1. Readonly FlatSelector dropdown: focus moves to root's catcher, real keys
                # navigate the dropdown instead of hitting FlatSelector._step / _on_open_click.
                sel = FlatSelector(app, values=("One", "Two", "Three"), state="readonly")
                sel.set("One")
                sel.pack()
                app.update()
                sel.focus_set()
                app.update()

                dd = sel.ensure_dropdown()
                dd.popup_for_combobox(sel)
                app.update()
                catcher = getattr(app, "_flat_popup_focus_catcher")
                self.assertIs(app.focus_get(), catcher)
                self.assertEqual(sel.get(), "One")

                catcher.event_generate("<Down>")
                app.update()
                # Underlying selector MUST NOT mutate until Return is pressed
                self.assertEqual(sel.get(), "One")
                self.assertTrue(dd.winfo_ismapped())

                catcher.event_generate("<Return>")
                app.update()
                # FlatDropdownMenu dispatches the selected command via after(1, cmd)
                done = tk.BooleanVar(app, value=False)
                app.after(20, lambda: done.set(True))
                app.wait_variable(done)
                self.assertFalse(dd.winfo_ismapped())
                self.assertEqual(sel.get(), "Two")

                # 2. "+ More ▾" StudioButton: real Down + Escape handled by catcher without error
                app.explorer_pane._btn_add_more.focus_set()
                app.explorer_pane._btn_add_more.invoke()
                app.update()
                more = app.explorer_pane._more_menu
                self.assertIs(app.focus_get(), catcher)
                catcher.event_generate("<Down>")
                app.update()
                self.assertIsNotNone(more._hovered_idx)
                catcher.event_generate("<Escape>")
                app.update()
                self.assertFalse(more.winfo_ismapped())
            finally:
                app.destroy()

    def test_reorder_sibling_node_downward_and_to_end(self) -> None:
        app = self._make_studio()
        try:
            tab = RibbonNode("tab", "tab_1", "Tools")
            grp = RibbonNode("group", "grp_1", "Main")
            a = RibbonNode("button", "btn_a", "A")
            b = RibbonNode("button", "btn_b", "B")
            c = RibbonNode("button", "btn_c", "C")
            for n in (a, b, c):
                grp.add_child(n)
            tab.add_child(grp)
            app.ribbon_model.add_child(tab)

            # Drag A downward onto B -> [B, A, C]
            app.reorder_sibling_node(a, b)
            self.assertEqual([n.node_id for n in grp.children], ["btn_b", "btn_a", "btn_c"])

            # Drag B downward onto last item C -> [A, C, B]
            app.reorder_sibling_node(b, c)
            self.assertEqual([n.node_id for n in grp.children], ["btn_a", "btn_c", "btn_b"])

            # Drag B upward onto first item A -> [B, A, C]
            app.reorder_sibling_node(b, a)
            self.assertEqual([n.node_id for n in grp.children], ["btn_b", "btn_a", "btn_c"])
        finally:
            app.destroy()

    def test_load_malformed_xml_rejected_cleanly_without_stale_state(self) -> None:
        import os
        import tempfile
        import zipfile
        from unittest.mock import patch

        with tempfile.TemporaryDirectory() as td:
            bad_xlsm = os.path.join(td, "Broken.xlsm")
            with zipfile.ZipFile(bad_xlsm, "w") as zf:
                zf.writestr("[Content_Types].xml", "<Types/>")
                zf.writestr("xl/workbook.xml", "<workbook/>")
                zf.writestr("customUI/customUI14.xml", "<customUI><ribbon><unclosed>")
            app = self._make_studio()
            try:
                with patch("ribbon_studio.ui.main_window.messagebox.showerror") as mock_err:
                    app.load_office_file(bad_xlsm)
                mock_err.assert_called_once()
                self.assertIsNone(app.work_copy)
                self.assertEqual(app.output_path, "")
                self.assertEqual(app.custom_icons, {})
                self.assertEqual(len(app.ribbon_model.children), 0)
            finally:
                app.destroy()

    def test_icon_cache_png_guard_builtin_copy_and_f9_flush(self) -> None:
        import io
        import os
        import tempfile
        from unittest.mock import patch
        from PIL import Image
        from ribbon_studio.constants import OFFICE_2010_NS
        from ribbon_studio.ui.icons import UIIconVault

        seed_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon><tabs>'
            '<tab idMso="TabHome"><group id="grp_1" label="My Group">'
            '<button id="btn_1" label="First"/>'
            "</group></tab></tabs></ribbon></customUI>"
        )
        with tempfile.TemporaryDirectory() as td:
            xlsm = os.path.join(td, "Guards.xlsm")
            _create_temp_xlsm(xlsm, seed_xml)
            fake_png = os.path.join(td, "renamed_jpeg.png")
            real_png = os.path.join(td, "valid_icon.png")
            Image.new("RGB", (16, 16), (255, 0, 0)).save(fake_png, format="JPEG")
            Image.new("RGBA", (32, 32), (3, 105, 161, 255)).save(real_png, format="PNG")

            app = self._make_studio()
            try:
                app.load_office_file(xlsm)
                app.update()

                # 1. UIIconVault shares cache between Tk root and child Frame masters
                p_root = UIIconVault.get_photos(32, master=app)
                p_frame = UIIconVault.get_photos(32, master=app.properties_inspector)
                self.assertIs(p_root, p_frame)

                # 2. Built-in idMso tab cannot be copied
                tab_home = app.ribbon_model.children[0]
                app.select_node_in_tree(tab_home)
                self.assertFalse(app.on_copy_node())

                # 3. CustomIconsPane rejects disguised JPEG and records Undo for valid PNG
                undo_before = len(app._tree_undo_stack)
                with (
                    patch("ribbon_studio.ui.icons_pane.filedialog.askopenfilenames", return_value=(fake_png,)),
                    patch("ribbon_studio.ui.icons_pane.messagebox.showerror") as mock_err,
                ):
                    app.icons_pane._on_import_png()
                mock_err.assert_called_once()
                self.assertEqual(len(app.custom_icons), 0)
                self.assertEqual(len(app._tree_undo_stack), undo_before)

                with patch("ribbon_studio.ui.icons_pane.filedialog.askopenfilenames", return_value=(real_png,)):
                    app.icons_pane._on_import_png()
                self.assertIn("valid_icon", app.custom_icons)
                self.assertEqual(len(app._tree_undo_stack), undo_before + 1)
                self.assertTrue(app.on_tree_undo())
                self.assertNotIn("valid_icon", app.custom_icons)

                # 4. F9 (on_test_in_office) flushes unsubmitted inspector edits before checking is_dirty()
                btn1 = app._find_node_by_key("btn_1")
                app.select_node_in_tree(btn1)
                app._mark_saved_state()
                self.assertFalse(app.is_dirty())
                ent = app.properties_inspector._pools["entry"][0]["ent"]
                ent.delete(0, tk.END)
                ent.insert(0, "Flushed By F9")
                with (
                    patch.object(app, "on_save", return_value=True) as mock_save,
                    patch("ribbon_studio.ui.main_window.launch_document_in_office") as mock_launch,
                ):
                    self.assertTrue(app.on_test_in_office())
                self.assertEqual(btn1.label, "Flushed By F9")
                mock_save.assert_called_once()
                mock_launch.assert_called_once()
            finally:
                app.destroy()


class TestUnifiedVbaCallbackWorkbench(unittest.TestCase):
    """GUI tests for the redesigned Unified Master-Detail VBA Callback Workbench."""

    def _make_studio(self):
        from ribbon_studio.ui.main_window import RibbonDesignerStudio

        app = RibbonDesignerStudio()
        app.withdraw()
        app.update()
        return app

    def test_unified_workbench_filters_add_menu_inline_diff_and_batch_sync(self) -> None:
        import os
        import tempfile
        from ribbon_studio.constants import OFFICE_2010_NS
        from ribbon_studio.core.vba_com import (
            VbaBatchSyncResult,
            VbaModuleInfo,
            VbaProjectSnapshot,
            parse_vba_procedures,
        )

        seed_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}" onLoad="Ribbon_OnLoad"><ribbon><tabs>'
            '<tab id="tab_1" label="Finance">'
            '<group id="grp_1" label="Actions">'
            '<button id="btn_run" label="Run Report" onAction="Run_Report" getEnabled="Check_CanRun"/>'
            '<checkBox id="chk_opt" label="Auto Mode" onAction="On_AutoMode" getPressed="Get_AutoMode"/>'
            '<editBox id="edt_note" label="Note" onChange="On_NoteChange" getText="Get_NoteText"/>'
            "</group></tab></tabs></ribbon></customUI>"
        )

        mod1_src = (
            "Option Explicit\n"
            "Sub Run_Report(control As IRibbonControl)\n"
            "    MsgBox \"OK\"\n"
            "End Sub\n\n"
            "Sub Check_CanRun()\n"
            "    ' old signature missing control + ByRef returnedVal\n"
            "End Sub\n\n"
            "Sub Ribbon_OnLoad()\n"
            "    ' old signature missing ribbon As IRibbonUI\n"
            "End Sub\n"
        )
        mod1_procs = parse_vba_procedures(mod1_src, "Module1")
        initial_snap = VbaProjectSnapshot(
            file_path="",
            host_app="Excel",
            modules=[VbaModuleInfo(name="Module1", module_type=1, procedures=mod1_procs, source_code=mod1_src)],
        )

        with tempfile.TemporaryDirectory() as td:
            xlsm = os.path.join(td, "Workbench.xlsm")
            _create_temp_xlsm(xlsm, seed_xml)
            app = self._make_studio()
            try:
                app.load_office_file(xlsm)
                app.workspace_tabs.select_tab("vba")
                app.update()

                initial_snap.file_path = app.work_copy.path
                app._on_vba_snapshot_updated(initial_snap)
                app.update()

                pane = app.macro_pane
                # All 7 callbacks across onLoad, onAction, onChange, getEnabled, getPressed, getText are shown
                by_attr = {(it.binding.node.node_id, it.binding.attr_name): it for it in pane._items}
                self.assertEqual(by_attr[("btn_run", "onAction")].status, "ready")
                self.assertEqual(by_attr[("btn_run", "getEnabled")].status, "sig_mismatch")
                self.assertEqual(by_attr[("customUI", "onLoad")].status, "sig_mismatch")
                self.assertEqual(by_attr[("chk_opt", "onAction")].status, "missing")
                self.assertEqual(by_attr[("chk_opt", "getPressed")].status, "missing")
                self.assertEqual(by_attr[("edt_note", "onChange")].status, "missing")
                self.assertEqual(by_attr[("edt_note", "getText")].status, "missing")

                # Badge reflects 1 ready out of 7 total assigned callbacks
                self.assertEqual(pane.badge_summary(), ("1/7", "warning"))

                # Filter pills filter accurately
                pane.set_filter("issues")
                self.assertEqual(len(pane._visible_items), 6)
                pane.set_filter("action")
                self.assertEqual(len(pane._visible_items), 3)
                pane.set_filter("dynamic")
                self.assertEqual(len(pane._visible_items), 4)
                pane.set_filter("all")
                self.assertEqual(len(pane._visible_items), 7)

                # Clicking a dynamic sig_mismatch row in cb_tree (even when another node is selected
                # in Explorer) must NOT snap back to onAction, and must show inline Before/After diff
                chk_opt = app._find_node_by_key("chk_opt")
                btn_run = app._find_node_by_key("btn_run")
                app.select_node_in_tree(chk_opt)
                app.update()
                ge_iid = next(
                    iid for iid, it in pane._iid_to_item.items()
                    if it.binding.node is btn_run and it.binding.attr_name == "getEnabled"
                )
                pane.cb_tree.selection_set(ge_iid)
                pane._on_list_select()
                app.update()
                self.assertEqual(pane._selected_key, (id(btn_run), "getEnabled"))
                code_text = pane.txt_code.get("1.0", "end-1c")
                self.assertIn("- Sub Check_CanRun()", code_text)
                self.assertIn("+ Public Sub Check_CanRun(control As IRibbonControl, ByRef returnedVal)", code_text)
                self.assertEqual(pane.btn_banner_primary.cget("text"), "Update Signature in VBA")

                # Selecting a missing row shows generated stub & Insert button targeting modRibbonCallbacks
                pane.select_binding(chk_opt, "getPressed")
                app.update()
                self.assertIn("Insert into [modRibbonCallbacks]", pane.btn_banner_primary.cget("text"))
                self.assertIn("ByRef returnedVal", pane.txt_code.get("1.0", "end-1c"))

                # + Add Callback menu opens and adds getVisible with Undo support
                app.select_node_in_tree(btn_run)
                undo_before = len(app._tree_undo_stack)
                pane._open_add_callback_menu()
                app.update()
                self.assertIsNotNone(pane._add_cb_menu)
                self.assertTrue(pane._add_cb_menu.winfo_ismapped())
                pane._add_cb_menu.close()
                pane._add_callback_for_node(btn_run, "getVisible")
                self.assertEqual(btn_run.attributes.get("getVisible"), "GetVisible_RunReport")
                self.assertEqual(len(app._tree_undo_stack), undo_before + 1)
                # Undo reverts the newly added dynamic callback cleanly
                self.assertTrue(app.on_tree_undo())
                btn_run = app._find_node_by_key("btn_run")
                self.assertNotIn("getVisible", btn_run.attributes)

                # Single-click Update Signature on a dynamic callback (getEnabled) passes callback_attr="getEnabled"
                single_ops = []

                def _capture_single(path: str, ops):
                    single_ops.extend(ops)
                    return VbaBatchSyncResult(
                        snapshot=initial_snap,
                        updated=[f"{ops[0].module_name}.{ops[0].procedure_name}"],
                        inserted=[],
                        created_modules=[],
                        saved_to_disk=False,
                    )

                pane._sync_fn = _capture_single
                pane.select_binding(btn_run, "getEnabled")
                app.update()
                pane._on_banner_primary_clicked()
                done1 = tk.BooleanVar(app, value=False)
                app.after(20, lambda: done1.set(True) if not pane.is_writing_vba() else app.after(20, lambda: done1.set(True)))
                app.wait_variable(done1)
                self.assertEqual(len(single_ops), 1)
                self.assertEqual(single_ops[0].action, "update_signature")
                self.assertEqual(single_ops[0].callback_attr, "getEnabled")
                self.assertEqual(single_ops[0].procedure_name, "Check_CanRun")

                # Sync All (6) opens batch preview with both UPDATE SIGNATURE diffs and INSERT NEW SUB stubs
                self.assertTrue(pane.btn_sync_all.winfo_manager())
                self.assertEqual(pane.btn_sync_all.cget("text"), "Sync All (6)")
                pane._on_sync_all_clicked()
                app.update()
                plan_text = pane.txt_code.get("1.0", "end-1c")
                self.assertIn("BATCH VBA SYNC PLAN", plan_text)
                self.assertIn("[UPDATE SIGNATURE] [Module1].Ribbon_OnLoad (onLoad)", plan_text)
                self.assertIn("+ Public Sub Ribbon_OnLoad(ribbon As IRibbonUI)", plan_text)
                self.assertIn("[UPDATE SIGNATURE] [Module1].Check_CanRun (getEnabled)", plan_text)
                self.assertIn("[INSERT NEW SUB]   [modRibbonCallbacks].Get_NoteText (getText)", plan_text)
                self.assertEqual(pane.btn_banner_primary.cget("text"), "Apply All (6)")

                # Applying batch sync calls sync_fn ONCE with all 6 operations and refreshes to 7/7 success
                captured_ops = []

                def _fake_sync(path: str, ops):
                    captured_ops.extend(ops)
                    updated_mod1 = (
                        "Option Explicit\n"
                        "Sub Run_Report(control As IRibbonControl)\nEnd Sub\n"
                        "Sub Check_CanRun(control As IRibbonControl, ByRef returnedVal)\nEnd Sub\n"
                        "Sub Ribbon_OnLoad(ribbon As IRibbonUI)\nEnd Sub\n"
                    )
                    new_mod = (
                        "Option Explicit\n"
                        "Sub On_AutoMode(control As IRibbonControl, pressed As Boolean)\nEnd Sub\n"
                        "Sub Get_AutoMode(control As IRibbonControl, ByRef returnedVal)\nEnd Sub\n"
                        "Sub On_NoteChange(control As IRibbonControl, text As String)\nEnd Sub\n"
                        "Sub Get_NoteText(control As IRibbonControl, ByRef returnedVal)\nEnd Sub\n"
                    )
                    synced_snap = VbaProjectSnapshot(
                        file_path=path,
                        host_app="Excel",
                        modules=[
                            VbaModuleInfo(
                                name="Module1",
                                module_type=1,
                                source_code=updated_mod1,
                                procedures=parse_vba_procedures(updated_mod1, "Module1"),
                            ),
                            VbaModuleInfo(
                                name="modRibbonCallbacks",
                                module_type=1,
                                source_code=new_mod,
                                procedures=parse_vba_procedures(new_mod, "modRibbonCallbacks"),
                            ),
                        ],
                    )
                    return VbaBatchSyncResult(
                        snapshot=synced_snap,
                        updated=["Module1.Ribbon_OnLoad", "Module1.Check_CanRun"],
                        inserted=[
                            "modRibbonCallbacks.On_AutoMode",
                            "modRibbonCallbacks.Get_AutoMode",
                            "modRibbonCallbacks.On_NoteChange",
                            "modRibbonCallbacks.Get_NoteText",
                        ],
                        created_modules=["modRibbonCallbacks"],
                        saved_to_disk=True,
                    )

                pane._sync_fn = _fake_sync
                pane._on_banner_primary_clicked()

                done = tk.BooleanVar(app, value=False)
                def _poll_done():
                    if not pane.is_writing_vba():
                        done.set(True)
                    else:
                        app.after(20, _poll_done)
                app.after(20, _poll_done)
                app.wait_variable(done)
                app.update()

                self.assertEqual(len(captured_ops), 6)
                self.assertEqual(
                    sum(1 for o in captured_ops if o.action == "update_signature"), 2
                )
                self.assertEqual(
                    sum(1 for o in captured_ops if o.action == "insert_sub"), 4
                )
                self.assertEqual(pane.badge_summary(), ("7/7", "success"))
                self.assertFalse(pane.btn_sync_all.winfo_manager())
            finally:
                app.destroy()


if __name__ == "__main__":
    unittest.main()
