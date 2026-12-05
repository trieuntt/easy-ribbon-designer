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


if __name__ == "__main__":
    unittest.main()
