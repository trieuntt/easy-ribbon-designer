"""Regression tests for code-review-advanced findings CR-021 .. CR-032 (remaining modules)."""

from pathlib import Path
import re
import time
import tkinter as tk
import unittest
from unittest import mock

from tests import answer_add_dialogs, load_starter_design, status_color, status_line
from ribbon_studio.core import validate_ribbon_xml, xml_to_model
from ribbon_studio.models import RibbonNode
from ribbon_studio.ui import MacroManagerDialog, RibbonDesignerStudio

NS = 'xmlns="http://schemas.microsoft.com/office/2009/07/customui"'
ROOT = Path(__file__).resolve().parent.parent


class TestRemainingModuleFixes(unittest.TestCase):
    def setUp(self) -> None:
        self.studio = RibbonDesignerStudio()
        self.studio.withdraw()
        self.studio.update_idletasks()
        load_starter_design(self.studio)

    def tearDown(self) -> None:
        if self.studio.winfo_exists():
            self.studio.destroy()

    def _pump(self, ms: int) -> None:
        end = time.time() + ms / 1000
        while time.time() < end:
            self.studio.update()
            time.sleep(0.01)

    def test_cr021_undo_never_restores_previous_document_xml(self) -> None:
        pane = self.studio.xml_pane
        pane.set_text("<customUI><!-- FILE A --></customUI>")
        pane.set_text("<customUI><!-- FILE B --></customUI>")
        for _ in range(2):
            try:
                self.studio.txt_xml.edit_undo()
            except tk.TclError:
                pass  # nothing to undo
        self.assertEqual(pane.get_text(), "<customUI><!-- FILE B --></customUI>")

        # The user's own typing after a load is still undoable
        self.studio.txt_xml.insert("end", " ")
        self.studio.txt_xml.edit_separator()
        self.studio.txt_xml.edit_undo()
        self.assertEqual(pane.get_text(), "<customUI><!-- FILE B --></customUI>")

    def test_cr022_declined_overwrite_leaves_divergence_warning_on_screen(self) -> None:
        studio = self.studio
        manual = studio.xml_pane.get_text().replace("Run Process", "Hand Edited")
        studio.xml_pane.set_text(manual)
        studio.selected_node = studio.ribbon_model.children[0]
        with mock.patch(
            "ribbon_studio.ui.main_window.prompt_text_dialog", return_value="Renamed"
        ), mock.patch("ribbon_studio.ui.main_window.messagebox.askyesno", return_value=False):
            studio.on_ctx_rename()
        self._pump(300)
        self.assertEqual(status_line(studio), "XML modified (not synced to Visual Tree)")
        self.assertIn("Save writes the XML Editor content", studio._message_detail)
        self.assertEqual(studio.xml_pane.get_text(), manual)

    def test_cr024_vba_views_are_read_only(self) -> None:
        mgr = MacroManagerDialog(self.studio)
        txt = mgr.txt_code
        self.assertEqual(str(txt.cget("state")), "disabled")
        before = txt.get("1.0", "end-1c")
        txt.insert("end", "\n' typed")  # ignored by a disabled Text
        self.assertEqual(txt.get("1.0", "end-1c"), before)
        mgr.destroy()

    def test_cr025_change_id_refused_for_builtin_tab(self) -> None:
        studio = self.studio
        tab = RibbonNode("tab", "TabHome", "")
        tab.attributes["idMso"] = "TabHome"
        studio.ribbon_model.add_child(tab)
        studio.selected_node = tab
        with mock.patch("ribbon_studio.ui.main_window.messagebox.showwarning") as warn, mock.patch(
            "ribbon_studio.ui.main_window.prompt_text_dialog"
        ) as prompt:
            studio.on_ctx_change_id()
        warn.assert_called_once()
        prompt.assert_not_called()
        self.assertEqual(tab.node_id, "TabHome")

    def test_cr026_ids_generated_under_idq_tab_are_valid(self) -> None:
        studio = self.studio
        model, _ = xml_to_model(
            f'<customUI {NS} xmlns:x="urn:s"><ribbon><tabs><tab idQ="x:Shared" label="S"/>'
            "</tabs></ribbon></customUI>"
        )
        studio.ribbon_model = model
        studio.refresh_tree_view()
        with mock.patch("ribbon_studio.ui.main_window.messagebox.askyesno", return_value=True):
            studio.sync_model_to_code()
        studio.selected_node = model.children[0]
        with answer_add_dialogs("Shared Group", "Shared Menu"):
            studio.on_add_group()
            studio.on_add_separator()
            studio.on_add_menu()
        grp = model.children[0].children[0]
        ids = [grp.node_id] + [c.node_id for c in grp.children]
        self.assertTrue(all(":" not in i for i in ids), ids)
        self.assertEqual(validate_ribbon_xml(studio.xml_pane.get_text()), [])

    def test_cr028_highlight_skips_commands_block(self) -> None:
        xml = (
            f'<customUI {NS}><commands><command idMso="FileSave" onAction="S"/></commands>'
            '<ribbon><tabs><tab id="t" label="T"><group id="g" label="G"><button idMso="FileSave"/>'
            "</group></tab></tabs></ribbon></customUI>"
        )
        self.studio.xml_pane.set_text(xml)
        model, _ = xml_to_model(xml)
        self.studio.xml_pane.highlight_node(model.children[0].children[0].children[0])
        rng = self.studio.txt_xml.tag_ranges("xml_active_node")
        self.assertEqual(self.studio.txt_xml.get(rng[0], rng[1]), '<button idMso="FileSave"/>')

    def test_cr029_preview_renders_button_without_size_as_normal(self) -> None:
        studio = self.studio
        model, _ = xml_to_model(
            f'<customUI {NS}><ribbon><tabs><tab id="t" label="T"><group id="g" label="G">'
            '<button id="b" label="B"/></group></tab></tabs></ribbon></customUI>'
        )
        studio.ribbon_model = model
        studio.sync_model_to_code()
        studio.notebook.select(studio.tab_preview)
        studio.update_live_preview()
        group = next(t for t in studio.preview_pane._shown.tabs if t.key == "t").groups[0]
        # No size -> normal: a stacked row (16px), not a large column (32px)
        self.assertEqual([c.kind for c in group.columns], ["stack"])
        self.assertEqual(group.columns[0].rows[0].items[0].size, "normal")

    def test_cr031_syntax_colors_stay_aligned_after_emoji(self) -> None:
        self.studio.xml_pane.set_text(
            f'<customUI {NS}><ribbon><tabs><tab id="t" label="\U0001f680 Rocket">'
            '<group id="g" label="G"/></tab></tabs></ribbon></customUI>'
        )
        txt = self.studio.txt_xml
        rng = txt.tag_ranges("xml_string")
        strings = [txt.get(rng[i], rng[i + 1]) for i in range(0, len(rng), 2)]
        self.assertIn('"\U0001f680 Rocket"', strings)
        self.assertIn('"G"', strings)


class TestLaunchAndBuildScripts(unittest.TestCase):
    def test_cr023_runtime_requirements_are_pinned_and_launcher_does_not_install(self) -> None:
        reqs = [
            line.strip()
            for line in (ROOT / "requirements.txt").read_text(encoding="utf-8").splitlines()
            if line.strip() and not line.startswith("#")
        ]
        self.assertTrue(reqs)
        self.assertTrue(all(re.fullmatch(r"[A-Za-z0-9_.-]+==[0-9][\w.]*", r) for r in reqs), reqs)
        self.assertNotIn("pip install -q", (ROOT / "run.bat").read_text(encoding="utf-8"))

    def test_cr027_build_script_never_auto_installs(self) -> None:
        self.assertNotIn('"pip", "install"', (ROOT / "build.py").read_text(encoding="utf-8"))

    def test_cr032_no_parse_time_errorlevel_inside_blocks(self) -> None:
        for name in ("run.bat", "build_exe.bat"):
            for line in (ROOT / name).read_text(encoding="utf-8").splitlines():
                if line.startswith((" ", "\t")):
                    self.assertNotIn("%errorlevel%", line, f"{name}: {line.strip()}")


if __name__ == "__main__":
    unittest.main()
