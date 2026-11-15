"""XML IDs come from the label typed when a node is added; renaming never changes them."""

import tkinter as tk
import unittest
from unittest import mock

from tests import load_starter_design, status_line
from ribbon_studio.core import VbaModuleInfo, VbaProjectSnapshot
from ribbon_studio.models import RE_NODE_ID, derive_node_id, id_core_from_label
from ribbon_studio.ui import RibbonDesignerStudio
from ribbon_studio.ui.dialogs import NewNodeDialog, prompt_label_id_dialog, tab_position_choices


class TestDeriveNodeId(unittest.TestCase):
    def test_prefix_pascal_case_and_vietnamese(self) -> None:
        self.assertEqual(derive_node_id("button", "Xuất báo cáo", set()), "btn_XuatBaoCao")
        self.assertEqual(derive_node_id("group", "run  report!", set()), "grp_RunReport")
        self.assertEqual(derive_node_id("tab", "Đặt hàng", set()), "tab_DatHang")
        self.assertEqual(derive_node_id("dropDown", "2024 sales", set()), "dd_2024Sales")
        self.assertEqual(derive_node_id("splitButton", "X", set()), "spl_X")
        self.assertEqual(derive_node_id("gallery", "Pics", set()), "gallery_Pics")  # no prefix entry

    def test_unique_suffix_and_empty(self) -> None:
        used = {"btn_Run", "btn_Run_2"}
        self.assertEqual(derive_node_id("button", "Run", used), "btn_Run_3")
        self.assertEqual(derive_node_id("button", "!!!", set()), "")
        self.assertEqual(id_core_from_label(""), "")

    def test_valid_id_pattern(self) -> None:
        for good in ("btn_Run", "_x", "A1"):
            self.assertTrue(RE_NODE_ID.match(good), good)
        for bad in ("1abc", "a-b", "a b", "x:y", ""):
            self.assertFalse(RE_NODE_ID.match(bad), bad)


class TestLabelIdDialog(unittest.TestCase):
    def setUp(self) -> None:
        self.root = tk.Tk()
        self.root.withdraw()

    def tearDown(self) -> None:
        self.root.destroy()

    def _run(self, steps):
        """Open the dialog, run `steps(dialog)` once it is shown, return the dialog result."""
        seen = {}

        def drive():
            dlg = next(
                (w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel)), None
            )
            if dlg is None:
                self.root.after(20, drive)
                return
            steps(dlg, seen)

        self.root.after(20, drive)
        result = prompt_label_id_dialog(self.root, "New Button", "button", {"btn_Taken"})
        return result, seen

    @staticmethod
    def _type(entry: tk.Entry, text: str) -> None:
        entry.delete(0, tk.END)
        entry.insert(0, text)
        entry.focus_force()
        entry.update()
        entry.event_generate("<KeyRelease>", keysym="a")
        entry.update()

    def test_id_follows_label_until_edited(self) -> None:
        def steps(dlg, seen):
            ent_label, ent_id = dlg._entries
            seen["ok_empty"] = str(dlg._ok.cget("state"))
            self._type(ent_label, "Run Report")
            seen["auto"] = ent_id.get()
            self._type(ent_label, "Taken")  # derived ID made unique
            seen["dedup"] = ent_id.get()
            self._type(ent_id, "btn_Custom")  # manual ID stops following the label
            self._type(ent_label, "Other")
            seen["manual"] = ent_id.get()
            self._type(ent_id, "btn_Taken")
            seen["ok_dup"] = str(dlg._ok.cget("state"))
            seen["msg_dup"] = dlg._msg.cget("text")
            self._type(ent_id, "1bad")
            seen["ok_bad"] = str(dlg._ok.cget("state"))
            self._type(ent_id, "btn_Final")
            dlg._ok.invoke()

        result, seen = self._run(steps)
        self.assertEqual(seen["ok_empty"], "disabled")  # a label is required
        self.assertEqual(seen["auto"], "btn_RunReport")
        self.assertEqual(seen["dedup"], "btn_Taken_2")
        self.assertEqual(seen["manual"], "btn_Custom")
        self.assertEqual(seen["ok_dup"], "disabled")
        self.assertIn("already used", seen["msg_dup"])
        self.assertEqual(seen["ok_bad"], "disabled")
        self.assertEqual((result.label, result.node_id), ("Other", "btn_Final"))
        self.assertIsNone(result.position)
        self.assertEqual(result.builtin_tab, "")

    def test_cancel_returns_none(self) -> None:
        def steps(dlg, _seen):
            self._type(dlg._entries[0], "Run")
            dlg.destroy()

        result, _ = self._run(steps)
        self.assertIsNone(result)


class TestNewNodeDialogPickers(unittest.TestCase):
    def setUp(self) -> None:
        self.root = tk.Tk()
        self.root.withdraw()

    def tearDown(self) -> None:
        self.root.destroy()

    def test_builtin_tab_changes_group_positions(self) -> None:
        tabs = [
            ("TabHome", "Home", [("GroupClipboard", "Clipboard"), ("GroupFont", "Font")]),
            ("TabView", "View", [("GroupZoom", "Zoom")]),
        ]
        dlg = NewNodeDialog(self.root, "New Group in Built-in Tab", "group", set(), builtin_tabs=tabs)
        self.assertEqual(
            list(dlg.cbo_position["values"]),
            ["End of the tab", "After Clipboard", "After Font", "Before Clipboard", "Before Font"],
        )
        dlg.cbo_tab.current(1)
        dlg._on_tab_changed()
        self.assertEqual(list(dlg.cbo_position["values"]), ["End of the tab", "After Zoom", "Before Zoom"])
        dlg.cbo_position.current(1)
        ent_label, _ent_id = dlg._entries
        ent_label.insert(0, "My View Tools")
        dlg._on_label_change()
        dlg._on_confirm()
        self.assertEqual(dlg.result.builtin_tab, "TabView")
        self.assertEqual(dlg.result.position, ("insertAfterMso", "GroupZoom"))
        self.assertEqual(dlg.result.node_id, "grp_MyViewTools")

    def test_captions_name_the_node_type(self) -> None:
        cases = (
            ("button", {}, ["Button Label:", "Button XML ID:"]),
            ("dropDown", {}, ["DropDown Label:", "DropDown XML ID:"]),
            ("tab", {"positions": [("End of the Ribbon", None)]},
             ["Tab Label:", "Tab XML ID:", "Tab Position:"]),
            ("group", {"builtin_tabs": [("TabHome", "Home", [("GroupFont", "Font")])]},
             ["Built-in Tab:", "Group Label:", "Group XML ID:", "Group Position in Tab:"]),
        )
        for node_type, extra, expected in cases:
            dlg = NewNodeDialog(self.root, "New", node_type, set(), **extra)
            self.assertEqual(dlg.captions, expected, node_type)
            dlg.destroy()

    def test_tab_positions(self) -> None:
        choices = tab_position_choices([("TabHome", "Home", []), ("TabData", "Data", [])])
        self.assertEqual(
            choices,
            [
                ("End of the Ribbon", None),
                ("After Home", ("insertAfterMso", "TabHome")),
                ("After Data", ("insertAfterMso", "TabData")),
                ("Before Home", ("insertBeforeMso", "TabHome")),
                ("Before Data", ("insertBeforeMso", "TabData")),
            ],
        )
        dlg = NewNodeDialog(self.root, "New Custom Tab", "tab", set(), positions=choices)
        self.assertIsNone(dlg.cbo_tab)
        self.assertEqual(dlg.cbo_position.get(), "End of the Ribbon")
        dlg.destroy()


class TestChangeXmlIdGuards(unittest.TestCase):
    def setUp(self) -> None:
        self.studio = RibbonDesignerStudio()
        self.studio.withdraw()
        load_starter_design(self.studio)
        self.btn = next(n for n in self.studio._node_map.values() if n.node_type == "button")
        self.studio.select_node_in_tree(self.btn)

    def tearDown(self) -> None:
        self.studio.destroy()

    def _change(self, new_id: str, confirm: bool = True):
        with mock.patch(
            "ribbon_studio.ui.main_window.prompt_text_dialog", return_value=new_id
        ), mock.patch(
            "ribbon_studio.ui.main_window.messagebox.askyesno", return_value=confirm
        ) as ask:
            self.studio.on_ctx_change_id()
        return ask

    def test_id_used_in_vba_asks_before_changing(self) -> None:
        src = (
            "Sub OnAny(control As IRibbonControl)\n"
            '  If control.Id = "btn_RunProcess" Then Beep\n'
            "End Sub\n"
        )
        self.studio.vba_snapshot = VbaProjectSnapshot(
            file_path="C:/x.xlsm",
            host_app="excel",
            modules=[VbaModuleInfo(name="modRibbon", module_type=1, source_code=src)],
        )
        ask = self._change("btn_New", confirm=False)
        self.assertIn("modRibbon", ask.call_args.args[1])
        self.assertEqual(self.btn.node_id, "btn_RunProcess")
        self._change("btn_New", confirm=True)
        self.assertEqual(self.btn.node_id, "btn_New")
        self.assertIn("btn_New", status_line(self.studio))

    def test_unused_id_changes_without_asking(self) -> None:
        ask = self._change("btn_Other")
        ask.assert_not_called()
        self.assertEqual(self.btn.node_id, "btn_Other")


if __name__ == "__main__":
    unittest.main()
