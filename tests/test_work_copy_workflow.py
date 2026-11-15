"""Working-copy workflow: open -> hidden working copy -> edits -> Save/Save As -> output file."""

import os
import tempfile
import time
import tkinter as tk
import types
import unittest
import zipfile
from unittest import mock

from tests import answer_add_dialogs, doc_state
from ribbon_studio.constants import CUSTOM_UI_14_PATH
from ribbon_studio.core import (
    create_work_copy,
    default_output_path,
    find_leftover_work_copy,
    inject_office_package,
    is_work_copy_path,
    read_office_package,
)
from ribbon_studio.ui import RibbonDesignerStudio


def _doc_line(studio) -> str:
    """Text of the Ribbon Explorer root row: ' <file name>   <state>'."""
    return studio.tree.item(studio._doc_root_item, "text")

NS = 'xmlns="http://schemas.microsoft.com/office/2009/07/customui"'


def _make_pkg(path: str, custom_xml: str | None = None) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
        zf.writestr("xl/workbook.xml", "<workbook/>")
        zf.writestr(
            "_rels/.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            'relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        if custom_xml:
            zf.writestr(CUSTOM_UI_14_PATH, custom_xml)


def _read(path: str) -> bytes:
    with open(path, "rb") as fh:
        return fh.read()


class TestWorkCopyCore(unittest.TestCase):
    def test_lifecycle_create_detect_refresh_discard(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "Book.xlsm")
            _make_pkg(src)
            original = _read(src)

            wc = create_work_copy(src)
            self.assertEqual(os.path.basename(wc.path), ".~erd_Book.xlsm")
            self.assertTrue(is_work_copy_path(wc.path))
            self.assertEqual(_read(wc.path), original)
            self.assertFalse(wc.recovered)
            self.assertEqual(find_leftover_work_copy(src), wc.path)
            self.assertEqual(sorted(os.listdir(tmp)), [".~erd_Book.xlsm", "Book.xlsm"])

            # A working copy can never be opened as an original
            with self.assertRaises(ValueError):
                create_work_copy(wc.path)

            # Recover keeps the leftover content (e.g. VBA edits made before a crash)
            with open(wc.path, "ab") as fh:
                fh.write(b"EDITED")
            recovered = create_work_copy(src, reuse_existing=True)
            self.assertTrue(recovered.recovered)
            self.assertTrue(_read(recovered.path).endswith(b"EDITED"))

            # Original modified on disk -> detected, refresh restores it into the working copy
            time.sleep(0.01)
            with open(src, "ab") as fh:
                fh.write(b"NEWER")
            os.utime(src, (time.time() + 5, time.time() + 5))
            self.assertTrue(recovered.source_changed())
            recovered.refresh_from_source()
            self.assertFalse(recovered.source_changed())
            self.assertEqual(_read(recovered.path), _read(src))

            recovered.discard()
            self.assertIsNone(find_leftover_work_copy(src))
            self.assertEqual(os.listdir(tmp), ["Book.xlsm"])

    def test_default_output_path_is_source_without_customui_suffix(self) -> None:
        folder = os.path.join("C:\\", "docs")
        self.assertEqual(
            default_output_path(os.path.join(folder, "Report.xlsm")),
            os.path.abspath(os.path.join(folder, "Report.xlsm")),
        )
        self.assertEqual(
            default_output_path(os.path.join(folder, "Report_CustomUI.xlsm")),
            os.path.abspath(os.path.join(folder, "Report_CustomUI.xlsm")),
        )

    def test_save_from_work_copy_refuses_work_copy_as_destination(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "Book.xlsm")
            _make_pkg(src)
            wc = create_work_copy(src)
            with self.assertRaises(ValueError):
                inject_office_package(wc.path, wc.path, f"<customUI {NS}/>")
            # Saving to src is directly supported
            inject_office_package(wc.path, src, f"<customUI {NS}/>")
            self.assertEqual(read_office_package(src).xml_path, CUSTOM_UI_14_PATH)
            wc.discard()


class TestStudioWorkCopyWorkflow(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = self._tmp.name
        self.src = os.path.join(self.tmp, "Report.xlsm")
        _make_pkg(
            self.src,
            f'<customUI {NS}><ribbon><tabs><tab id="t" label="T"><group id="g" label="G">'
            '<button id="b" label="B" onAction="Go"/></group></tab></tabs></ribbon></customUI>',
        )
        self.original = _read(self.src)
        self.studio = RibbonDesignerStudio()
        self.studio.withdraw()

    def tearDown(self) -> None:
        if self._alive():
            self.studio.destroy()
        self._tmp.cleanup()

    def _load(self) -> None:
        with mock.patch("ribbon_studio.ui.main_window.messagebox.showinfo"):
            self.studio.load_office_file(self.src)

    def test_open_creates_hidden_work_copy_and_reads_from_it(self) -> None:
        self._load()
        wc = self.studio.work_copy
        self.assertEqual(wc.source_path, os.path.abspath(self.src))
        self.assertTrue(os.path.exists(wc.path))
        self.assertEqual(self.studio.output_path, os.path.abspath(self.src))
        self.assertTrue(_doc_line(self.studio).strip().startswith("Report.xlsm"))
        self.assertEqual(doc_state(self.studio), "")
        self.assertFalse(self.studio.is_dirty())
        self.assertEqual(self.studio.title().split(" — ")[0], "Report.xlsm")

    def test_save_then_close_cleans_work_copy_and_saves_directly_to_opened_file(self) -> None:
        self._load()
        work_path = self.studio.work_copy.path
        self.assertTrue(self.studio.on_save())
        self.assertIn('id="b"', read_office_package(self.src).xml_content)

        self.studio.on_close_request()  # clean -> no prompt
        self.assertFalse(self._alive())
        self.assertFalse(os.path.exists(work_path))

    def _alive(self) -> bool:
        try:
            return bool(self.studio.winfo_exists())
        except Exception:
            return False

    def test_close_with_unsaved_changes_prompts_save_dont_save_cancel(self) -> None:
        self._load()
        self.studio._on_vba_modified()
        self.assertTrue(self.studio.is_dirty())
        self.assertTrue(self.studio.title().startswith("• "))

        with mock.patch(
            "ribbon_studio.ui.main_window.messagebox.askyesnocancel", return_value=None
        ) as ask:
            self.studio.on_close_request()
        ask.assert_called_once()
        self.assertTrue(self._alive())

        work_path = self.studio.work_copy.path
        with mock.patch("ribbon_studio.ui.main_window.messagebox.askyesnocancel", return_value=False):
            self.studio.on_close_request()
        self.assertFalse(self._alive())
        self.assertFalse(os.path.exists(work_path))

    def test_leftover_work_copy_offers_recovery(self) -> None:
        leftover = create_work_copy(self.src)
        with open(leftover.path, "ab") as fh:
            fh.write(b"")
        with mock.patch(
            "ribbon_studio.ui.main_window.messagebox.askyesnocancel", return_value=True
        ) as ask:
            self._load()
        ask.assert_called_once()
        self.assertTrue(self.studio.work_copy.recovered)
        self.assertTrue(self.studio.is_dirty())  # recovered VBA edits are unsaved work

        # Cancel on the recovery prompt keeps the current document untouched
        other = os.path.join(self.tmp, "Other.xlsm")
        _make_pkg(other)
        create_work_copy(other)
        current = self.studio.work_copy
        with mock.patch(
            "ribbon_studio.ui.main_window.messagebox.askyesnocancel", return_value=None
        ), mock.patch("ribbon_studio.ui.main_window.messagebox.showinfo"):
            self.studio.load_office_file(other)
        self.assertIs(self.studio.work_copy, current)

    def test_original_changed_on_disk_asks_to_reload_before_save(self) -> None:
        self._load()
        os.utime(self.src, (time.time() + 10, time.time() + 10))
        with mock.patch(
            "ribbon_studio.ui.main_window.messagebox.askyesnocancel", return_value=None
        ) as ask, mock.patch("ribbon_studio.ui.main_window.filedialog.asksaveasfilename") as save:
            self.assertFalse(self.studio.on_save())
        ask.assert_called_once()
        save.assert_not_called()

        with mock.patch(
            "ribbon_studio.ui.main_window.messagebox.askyesnocancel", return_value=True
        ):
            self.assertTrue(self.studio.on_save())
        self.assertFalse(self.studio.work_copy.source_changed())


    def test_existing_output_asks_once_before_replacing_if_different_file(self) -> None:
        out = os.path.join(self.tmp, "Different_Existing.xlsm")
        with open(out, "wb") as fh:
            fh.write(b"OLDER OUTPUT")
        self._load()
        self.studio.output_path = out
        self.studio._output_confirmed = False

        with mock.patch(
            "ribbon_studio.ui.main_window.messagebox.askyesno", return_value=False
        ) as ask:
            self.assertFalse(self.studio.on_save())
        ask.assert_called_once()
        self.assertEqual(_read(out), b"OLDER OUTPUT")

        with mock.patch(
            "ribbon_studio.ui.main_window.messagebox.askyesno", return_value=True
        ) as ask:
            self.assertTrue(self.studio.on_save())
        ask.assert_called_once()
        self.assertEqual(read_office_package(out).xml_path, CUSTOM_UI_14_PATH)

        # Later Saves in this session go straight through
        self.studio._on_vba_modified()
        with mock.patch("ribbon_studio.ui.main_window.messagebox.askyesno") as ask_again:
            self.assertTrue(self.studio.on_save())
        ask_again.assert_not_called()

    def test_status_line_tracks_no_changes_unsaved_saved(self) -> None:
        self.assertTrue(_doc_line(self.studio).strip().startswith("No document"))
        self._load()
        self.assertEqual(doc_state(self.studio), "")
        self.studio._on_vba_modified()
        self.assertEqual(doc_state(self.studio), "Unsaved")
        self.assertIn("Unsaved: VBA code", self.studio._get_document_status_tooltip())
        self.assertTrue(self.studio.on_save())
        self.assertEqual(doc_state(self.studio), "Saved")
        self.assertIn("All changes saved at", self.studio._get_document_status_tooltip())


    def test_long_file_name_is_shortened_in_status_line(self) -> None:
        long_src = os.path.join(self.tmp, "Quarterly Regional Sales Performance Dashboard 2026.xlsm")
        _make_pkg(long_src)
        with mock.patch("ribbon_studio.ui.main_window.messagebox.showinfo"):
            self.studio.load_office_file(long_src)
        shown = _doc_line(self.studio).strip().split("   ")[0]
        self.assertLessEqual(len(shown), 48)
        self.assertIn("…", shown)
        self.assertTrue(shown.endswith(".xlsm"))
        self.assertIn(os.path.basename(self.studio.output_path), self.studio._get_document_status_tooltip())


    def test_tree_root_is_the_document_and_holds_the_ribbon(self) -> None:
        studio = self.studio
        root = studio._doc_root_item
        self.assertEqual(studio.tree.parent(root), "")
        self.assertEqual(studio.tree.get_children(""), (root,))
        self.assertIn("document", studio.tree.item(root, "tags"))

        self._load()
        root = studio._doc_root_item
        tab = studio.ribbon_model.children[0]
        self.assertEqual(studio.tree.parent(studio._item_map[tab]), root)
        self.assertTrue(_doc_line(studio).strip().startswith("Report.xlsm"))

        # Only the italic state label changes color; the file name row keeps its normal color
        self.assertEqual(doc_state(studio), "")  # nothing edited yet
        studio._on_vba_modified()
        self.assertEqual(doc_state(studio), "Unsaved")
        lbl = studio._doc_state_lbl
        self.assertEqual(lbl.cget("fg"), studio._MESSAGE_COLORS["warning"])
        self.assertIn("italic", str(lbl.cget("font")))
        self.assertEqual(studio.tree.item(root, "tags"), ("document",))
        name_x = studio.tree.bbox(root, "#0")[0]
        self.assertGreater(lbl.winfo_x(), name_x + 100)  # placed after the file name
        self.assertTrue(studio.on_save())
        self.assertEqual(doc_state(studio), "Saved")
        self.assertEqual(lbl.cget("fg"), studio._MESSAGE_COLORS["success"])

        # Selecting the root clears the control selection (Delete/Rename must not hit it)
        studio.select_node_in_tree(tab)
        self.assertIs(studio.selected_node, tab)
        studio.tree.selection_set(root)
        studio._on_tree_select()
        self.assertIsNone(studio.selected_node)

        # Double-click on the root never opens the rename prompt
        studio.update_idletasks()
        bbox = studio.tree.bbox(root)
        if bbox:
            with mock.patch("ribbon_studio.ui.main_window.prompt_text_dialog") as prompt:
                studio._on_tree_double_click(types.SimpleNamespace(y=bbox[1] + 2))
            prompt.assert_not_called()

    def test_tree_root_context_menu_offers_open_save_save_as(self) -> None:
        studio = self.studio
        studio.deiconify()
        studio.update_idletasks()

        def popup_menu():
            bbox = studio.tree.bbox(studio._doc_root_item)
            event = types.SimpleNamespace(y=bbox[1] + 2, x_root=10, y_root=10)
            with mock.patch.object(tk.Menu, "tk_popup", autospec=True) as popup:
                studio._on_tree_right_click(event)
            menu = popup.call_args[0][0]
            return {
                menu.entrycget(i, "label"): menu.entrycget(i, "state")
                for i in range(menu.index("end") + 1)
                if menu.type(i) in ("command", "cascade")
            }

        studio.update()
        entries = popup_menu()
        self.assertEqual(
            entries,
            {
                "Open...": "normal",
                "Save": "disabled",
                "Save As...": "disabled",
                "New Custom Tab...": "disabled",
                "New Group in Built-in Tab...": "disabled",
                "Manage Icons...": "disabled",
                "Remove Custom UI...": "disabled",
            },
        )
        self._load()
        studio.update()
        self.assertEqual(
            popup_menu(),
            {
                "Open...": "normal",
                "Save": "normal",
                "Save As...": "normal",
                "New Custom Tab...": "normal",
                "New Group in Built-in Tab...": "normal",
                "Manage Icons...": "normal",
                "Remove Custom UI...": "normal",
            },
        )


    def test_studio_starts_empty_without_starter_sample(self) -> None:
        studio = self.studio
        self.assertEqual(studio.ribbon_model.children, [])
        self.assertEqual(studio.xml_pane.get_text(), "")
        self.assertEqual(studio.tree.item(studio._doc_root_item, "text").strip(), "No document loaded")
        # No guidance row before a file is open: "No document loaded" says it all
        self.assertEqual(studio.tree.get_children(studio._doc_root_item), ())
        self.assertEqual(doc_state(studio), "")
        self.assertNotIn("bold", str(studio.tree.tag_configure("document", "font")))
        self.assertEqual(str(studio.btn_custom_icons.cget("state")), "disabled")

    def test_opening_file_without_custom_ui_starts_empty_then_new_tab_allowed(self) -> None:
        studio = self.studio
        self._load()  # Report.xlsm has a ribbon
        self.assertTrue(studio.ribbon_model.children)

        blank = os.path.join(self.tmp, "Blank.xlsm")
        _make_pkg(blank)
        with mock.patch("ribbon_studio.ui.main_window.messagebox.showinfo"):
            studio.load_office_file(blank)
        # Previous design is NOT carried over: the Ribbon starts empty
        self.assertEqual(studio.ribbon_model.children, [])
        self.assertEqual(studio.xml_pane.get_text(), "")
        self.assertFalse(studio.is_dirty())
        self.assertEqual(str(studio.btn_custom_icons.cget("state")), "normal")

        with answer_add_dialogs("Reports"):
            studio.on_add_tab()  # the file row's New Tab: the design is built in the tree
        self.assertEqual(len(studio.ribbon_model.children), 1)
        self.assertIn("<tab ", studio.xml_pane.get_text())
        self.assertTrue(studio.is_dirty())


    def test_action_button_column_opens_row_menu_and_hint_rows(self) -> None:
        studio = self.studio
        studio.deiconify()
        blank = os.path.join(self.tmp, "Blank.xlsm")
        _make_pkg(blank)
        with mock.patch("ribbon_studio.ui.main_window.messagebox.showinfo"):
            studio.load_office_file(blank)
        studio.update()
        root = studio._doc_root_item
        # Empty document: guidance row points at the file's menu, and has no ⋯ itself
        self.assertTrue(
            studio.tree.item(studio._hint_item, "text").strip().endswith(
                "→ New Custom Tab / Built-in Group"
            )
        )
        self.assertFalse(studio._row_has_menu(studio._hint_item))

        # ⋯ appears on the hovered row only
        bbox = studio.tree.bbox(root)
        row_tip = studio._get_document_status_tooltip()
        studio._on_tree_motion(types.SimpleNamespace(x=bbox[0] + 5, y=bbox[1] + 2, x_root=0, y_root=0))
        self.assertEqual(studio.tree.set(root, "actions"), "⋯")
        # Over the ⋯ cell the button's own tooltip replaces the row's details card
        cell = studio.tree.bbox(root, "actions")
        with mock.patch.object(studio.hover_tooltip, "schedule") as schedule_tip:
            studio._on_tree_motion(
                types.SimpleNamespace(x=cell[0] + 5, y=cell[1] + 2, x_root=0, y_root=0)
            )
        self.assertTrue(schedule_tip.call_args[0][0]().startswith("Actions"))
        with mock.patch.object(studio.hover_tooltip, "schedule") as schedule_tip:
            studio._on_tree_motion(
                types.SimpleNamespace(x=bbox[0] + 5, y=bbox[1] + 2, x_root=0, y_root=0)
            )
        self.assertEqual(schedule_tip.call_args[0][0](), row_tip)
        studio._on_tree_leave()
        self.assertEqual(studio.tree.set(root, "actions"), "")

        # Clicking the ⋯ cell opens the same menu as right-click; New Tab asks its Label + ID
        cell = studio.tree.bbox(root, "actions")
        with mock.patch.object(tk.Menu, "tk_popup", autospec=True) as popup:
            result = studio._on_tree_click(types.SimpleNamespace(x=cell[0] + 5, y=cell[1] + 2))
        self.assertEqual(result, "break")
        menu = popup.call_args[0][0]
        labels = [menu.entrycget(i, "label") for i in range(menu.index("end") + 1)
                  if menu.type(i) in ("command", "cascade")]
        self.assertIn("New Custom Tab...", labels)
        self.assertIn("New Group in Built-in Tab...", labels)
        new_tab_idx = next(
            i for i in range(menu.index("end") + 1)
            if menu.type(i) == "command" and menu.entrycget(i, "label") == "New Custom Tab..."
        )
        with answer_add_dialogs("Reports", "Export"):
            menu.invoke(new_tab_idx)
            tab = studio.ribbon_model.children[0]
            self.assertEqual(tab.children, [])
            self.assertEqual(studio._hint_item, "")  # guidance row gone once there is content
            studio.on_add_group()  # from the tab's menu
        self.assertEqual([g.node_id for g in tab.children], ["grp_Export"])

        # The selected row keeps its ⋯; keyboard Shift+F10 opens its menu
        grp_item = studio._item_map[tab.children[0]]
        studio.tree.selection_set(grp_item)
        studio._on_tree_select()
        self.assertEqual(studio.tree.set(grp_item, "actions"), "⋯")
        with mock.patch.object(tk.Menu, "tk_popup", autospec=True) as popup:
            studio._on_tree_menu_key()
        popup.assert_called_once()

    def test_save_as_creates_new_file_and_switches_active_document(self) -> None:
        studio = self.studio
        self._load()
        new_dest = os.path.join(self.tmp, "Exported_Copy.xlsm")

        with mock.patch("ribbon_studio.ui.main_window.filedialog.asksaveasfilename", return_value=new_dest):
            self.assertTrue(studio.on_save_as())

        self.assertTrue(os.path.exists(new_dest))
        self.assertEqual(read_office_package(new_dest).xml_path, CUSTOM_UI_14_PATH)
        self.assertEqual(studio.output_path, new_dest)
        self.assertEqual(studio.work_copy.source_path, os.path.abspath(new_dest))
        self.assertTrue(_doc_line(studio).strip().startswith("Exported_Copy.xlsm"))

    def test_warning_when_file_open_in_another_app(self) -> None:
        target = os.path.join(self.tmp, "LockedDoc.xlsm")
        _make_pkg(target)
        # Create an Office lock file ~$LockedDoc.xlsm to simulate Office having it open
        lock_file = os.path.join(self.tmp, "~$LockedDoc.xlsm")
        with open(lock_file, "w") as fh:
            fh.write("lock")

        with mock.patch("ribbon_studio.ui.main_window.messagebox.showwarning") as warn_mock, \
             mock.patch("ribbon_studio.ui.main_window.messagebox.showinfo"):
            self.studio.load_office_file(target)

        warn_mock.assert_called()
        self.assertIn("File In Use Warning", [call.args[0] for call in warn_mock.call_args_list])


if __name__ == "__main__":
    unittest.main()
