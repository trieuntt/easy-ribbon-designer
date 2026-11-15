import io
import os
import shutil
import tempfile
import time
import tkinter as tk
from tkinter import ttk
import types
import unittest
from unittest import mock
import zipfile

from PIL import Image

from tests import (
    ROUNDTRIP_XML,
    answer_add_dialogs,
    doc_state,
    load_starter_design,
    status_color,
    status_line,
)
from ribbon_studio import config
from ribbon_studio.constants import CUSTOM_UI_14_PATH
from ribbon_studio.core import (
    VbaModuleInfo,
    VbaProjectSnapshot,
    VbaSignatureUpdateResult,
    VbaTrustAccessError,
    parse_vba_procedures,
    read_office_package,
    validate_ribbon_xml,
)
from ribbon_studio.models import RibbonNode
from ribbon_studio.ui import (
    CustomIconManagerDialog,
    DropdownItemsDialog,
    IconPickerDialog,
    MacroManagerDialog,
    RibbonDesignerStudio,
)
from ribbon_studio.ui.context_menu import (
    show_macro_actions_menu,
    show_tree_context_menu,
)


def _doc_line(studio) -> str:
    """Text of the Ribbon Explorer root row: ' <file name>   <state>'."""
    return studio.tree.item(studio._doc_root_item, "text")


def _make_tiny_png_bytes() -> bytes:
    buf = io.BytesIO()
    img = Image.new("RGBA", (16, 16), (2, 132, 199, 255))
    img.save(buf, format="PNG")
    return buf.getvalue()


def _create_blank_xlsm(path: str) -> None:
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


def _sample_com_snapshot(file_path: str = "C:/Temp/MockBook.xlsm") -> VbaProjectSnapshot:
    src1 = (
        "Public Sub OnExportCsv(control As IRibbonControl)\n"
        '    MsgBox "Export CSV"\n'
        "End Sub\n\n"
        "Sub DuplicateRun()\n"
        '    MsgBox "Mod1"\n'
        "End Sub\n"
    )
    src2 = (
        "Sub DuplicateRun()\n"
        '    MsgBox "Mod2"\n'
        "End Sub\n\n"
        "Private Sub InternalHelper()\n"
        "End Sub\n"
    )
    return VbaProjectSnapshot(
        file_path=file_path,
        host_app="excel",
        modules=[
            VbaModuleInfo(
                name="modRibbon",
                module_type=1,
                source_code=src1,
                procedures=parse_vba_procedures(src1, "modRibbon", 1),
            ),
            VbaModuleInfo(
                name="modExtra",
                module_type=1,
                source_code=src2,
                procedures=parse_vba_procedures(src2, "modExtra", 1),
            ),
        ],
        opened_from_active=False,
    )


class TestRibbonDesignerStudioEndToEnd(unittest.TestCase):
    def setUp(self) -> None:
        self.studio = RibbonDesignerStudio()
        self.studio.withdraw()
        self.studio.update_idletasks()
        load_starter_design(self.studio)

    def tearDown(self) -> None:
        if self.studio.winfo_exists():
            self.studio.destroy()

    def test_initial_tree_xml_vba_preview_and_hover(self) -> None:
        self.assertGreaterEqual(len(self.studio._node_map), 5)
        self.assertIn("MY TOOLS", self.studio.xml_pane.get_text())
        self.assertFalse(hasattr(self.studio, "vba_pane"))  # VBA lives in the Macro Manager
        self.assertFalse(hasattr(self.studio, "lbl_summary"))
        self.assertFalse(hasattr(self.studio, "status_bar"))
        self.assertFalse(hasattr(self.studio, "txt_status"))  # one status line, no box
        self.assertEqual(status_color(self.studio), config.C_TEXT_SECONDARY)
        self.assertEqual(status_line(self.studio), "Ready")
        self.assertEqual(self.studio._message_detail, "")
        self.assertFalse(hasattr(self.studio, "left_tab_bar"))  # no "Explorer" tab any more
        self.assertIn(
            "COM Status: Not read yet",
            self.studio.btn_macros._hover_tooltip.resolve_text(),
        )

        # Test XML tag priority & active node highlighting
        btn_node = next(n for n in self.studio._node_map.values() if n.node_type == "button")
        self.studio.select_node_in_tree(btn_node)
        self.assertIs(self.studio.selected_node, btn_node)
        self.assertTrue(self.studio.txt_xml.tag_ranges("xml_active_node"))
        self.assertTrue(self.studio.txt_xml.tag_ranges("xml_tag"))
        self.assertTrue(self.studio.txt_xml.tag_ranges("xml_string"))

        # 1-pass XML highlighter must not mis-highlight `=` inside string attributes or tags in comments
        self.studio.xml_pane.set_text(
            '<!-- <fake attr="1"/> -->\n<customUI><button id="b1" label="a=b <x>"/></customUI>'
        )
        self.assertEqual(self.studio.txt_xml.tag_names("1.8"), ("xml_comment",))
        self.assertNotIn("xml_attr", self.studio.txt_xml.tag_names("2.35"))

        # Check VBA syntax highlighting in the Macro Manager code block
        mgr = MacroManagerDialog(self.studio)
        mgr._set_code(
            "Option Explicit\n"
            "' Single quote comment\n"
            "x = 42 : rem inline comment\n"
            "Public Sub OnTest(control As IRibbonControl)\n"
            '    MsgBox "Sub \'quoted\'", vbInformation\n'
            "End Sub"
        )
        self.assertTrue(mgr.txt_code.tag_ranges("vba_keyword"))
        self.assertTrue(mgr.txt_code.tag_ranges("vba_proc"))
        self.assertTrue(mgr.txt_code.tag_ranges("vba_type"))
        self.assertTrue(mgr.txt_code.tag_ranges("vba_string"))
        self.assertTrue(mgr.txt_code.tag_ranges("vba_comment"))
        self.assertTrue(mgr.txt_code.tag_ranges("vba_number"))
        self.assertEqual(mgr.txt_code.tag_names("3.12"), ("vba_comment",))
        self.assertEqual(mgr.txt_code.tag_names("5.13"), ("vba_string",))
        mgr.destroy()

        # Test LineNumberGutter dynamic width scaling & line click selection
        self.studio.xml_pane.line_gutter.redraw()
        w_short = self.studio.xml_pane.line_gutter._current_width
        self.studio.xml_pane.set_text("\n".join(f"<!-- line {i} -->" for i in range(1, 1205)))
        self.studio.xml_pane.line_gutter.redraw()
        w_long = self.studio.xml_pane.line_gutter._current_width
        self.assertGreater(w_long, w_short)
        self.studio.xml_pane.line_gutter._select_lines(2, 3)
        sel_text = self.studio.txt_xml.get("sel.first", "sel.last")
        self.assertIn("line 2", sel_text)
        self.assertIn("line 3", sel_text)
        # Editor now holds unsynced manual text -> overwriting it requires confirmation
        with mock.patch(
            "ribbon_studio.ui.main_window.messagebox.askyesno", return_value=True
        ) as ask_overwrite:
            self.studio.sync_model_to_code()
        ask_overwrite.assert_called_once()

        # Test hover styling attaches and clears cleanly
        btn_iid = self.studio._item_map[btn_node]
        self.studio.tree.see(btn_iid)
        self.studio.tree.selection_remove(*self.studio.tree.selection())
        self.studio.update_idletasks()
        bbox = self.studio.tree.bbox(btn_iid)
        if bbox:
            evt = types.SimpleNamespace(x=bbox[0] + 5, y=bbox[1] + 2, x_root=50, y_root=50)
            self.studio._on_tree_motion(evt)
            self.assertEqual(self.studio._hovered_tree_item, btn_iid)
            self.assertIn("row_hover", self.studio.tree.item(btn_iid, "tags"))
            self.studio._on_tree_leave()
            self.assertIsNone(self.studio._hovered_tree_item)
            self.assertNotIn("row_hover", self.studio.tree.item(btn_iid, "tags"))

    def test_tree_crud_reordering_icons_and_xml_sync(self) -> None:
        studio = self.studio
        tab_node = next(n for n in studio.ribbon_model.children if n.node_type == "tab")
        grp_node = tab_node.children[0]
        studio.selected_node = grp_node

        initial_ctrl_count = len(grp_node.children)
        with answer_add_dialogs(
            "Xuất báo cáo", "Pick Region", "Year", "More", "Totals", "Live"
        ) as asked:
            studio.on_add_button()
            studio.on_add_dropdown()
            studio.on_add_editbox()
            studio.on_add_separator()  # no Label / ID dialog for a separator
            studio.on_add_menu()
            studio.on_add_special_control("checkBox")
            studio.on_add_special_control("toggleButton")
        self.assertEqual(asked.call_count, 6)
        self.assertEqual(len(grp_node.children), initial_ctrl_count + 7)
        added = grp_node.children[initial_ctrl_count:]
        self.assertEqual(
            [c.node_id for c in added if c.node_type != "separator"],
            ["btn_XuatBaoCao", "dd_PickRegion", "eb_Year", "mnu_More", "chk_Totals", "tgl_Live"],
        )
        self.assertEqual(added[0].label, "Xuất báo cáo")
        # No sample children and no placeholder macros any more
        self.assertTrue(all(not c.children for c in added))
        self.assertTrue(
            all("onAction" not in c.attributes and "onChange" not in c.attributes for c in added)
        )
        # Cancelling the dialog adds nothing
        with mock.patch(
            "ribbon_studio.ui.main_window.prompt_label_id_dialog", return_value=None
        ):
            studio.on_add_button()
        self.assertEqual(len(grp_node.children), initial_ctrl_count + 7)

        # Verify LivePreviewPane handles every control type & custom icon without error
        png_bytes = _make_tiny_png_bytes()
        studio.register_custom_icon("testBadge", png_bytes)
        new_btn = next(c for c in grp_node.children if c.node_id == "btn_XuatBaoCao")
        studio.selected_node = new_btn
        studio.on_ctx_set_custom_image("testBadge")
        studio.on_ctx_set_size("normal")
        studio.on_ctx_toggle_show_label()
        studio.on_ctx_toggle_show_icon()
        studio.assign_macro(studio.selected_node, "modMain.HandleClick")
        studio.update_live_preview()

        self.assertEqual(new_btn.attributes["image"], "testBadge")
        self.assertEqual(new_btn.attributes["size"], "normal")
        self.assertIn('onAction="modMain.HandleClick"', studio.xml_pane.get_text())
        mgr = MacroManagerDialog(studio, node=new_btn)
        self.assertIn("Place in module: [modMain]", mgr.txt_code.get("1.0", "end-1c"))
        mgr.destroy()

        # Remove custom icon clears reference from node
        studio.remove_custom_icon("testBadge")
        self.assertNotIn("image", new_btn.attributes)

        # Reorder down/up
        studio.select_node_in_tree(new_btn)
        idx_before = grp_node.children.index(new_btn)
        studio.on_move_down()
        self.assertEqual(grp_node.children.index(new_btn), idx_before + 1)
        studio.on_move_up()
        self.assertEqual(grp_node.children.index(new_btn), idx_before)

        # Delete node cleanly with confirmation patched
        studio.select_node_in_tree(new_btn)
        with mock.patch("ribbon_studio.ui.main_window.messagebox.askyesno", return_value=True):
            studio.on_ctx_delete()
        self.assertNotIn(new_btn, grp_node.children)

        # Hand-written XML -> Sync to Visual roundtrip (including preserved blocks)
        studio.xml_pane.set_text(ROUNDTRIP_XML["Repurpose Office Commands (Save/Print)"])
        with mock.patch("ribbon_studio.ui.main_window.messagebox.showinfo"):
            studio.on_sync_xml_to_model()

        self.assertGreater(len(studio.ribbon_model.active_preserved_tags()), 0)
        self.assertIn("Synchronized XML into Visual Tree.", status_line(studio))
        self.assertEqual(status_color(studio), config.C_XML_STRING)
        self.assertIn("Preserved", studio.tab_bar.get_tab_tooltip_text(studio.tab_xml))
        with mock.patch("ribbon_studio.ui.main_window.messagebox.showinfo"):
            studio.on_validate_xml()
        studio.on_format_xml()

    def test_office_package_ui_inject_load_and_clean_roundtrip(self) -> None:
        studio = self.studio
        png_bytes = _make_tiny_png_bytes()
        studio.register_custom_icon("companyMark", png_bytes)

        btn = next(n for n in studio._node_map.values() if n.node_type == "button")
        studio.selected_node = btn
        studio.on_ctx_set_custom_image("companyMark")
        studio.assign_macro(studio.selected_node, "RunCompanyJob")

        with tempfile.TemporaryDirectory() as tmp:
            src_file = os.path.join(tmp, "template.xlsm")
            out_file = src_file
            _create_blank_xlsm(src_file)

            self.assertTrue(_doc_line(studio).strip().startswith("No document"))
            self.assertTrue(studio._attach_document(src_file))
            studio.vba_snapshot = _sample_com_snapshot(src_file)

            # Opening sets the output directly to the original file; the status line shows it
            work_path = os.path.join(tmp, ".~erd_template.xlsm")
            self.assertEqual(studio.work_copy.path, work_path)
            self.assertTrue(os.path.exists(work_path))
            self.assertEqual(studio.output_path, out_file)
            self.assertTrue(_doc_line(studio).strip().startswith("template.xlsm"))

            # Save writes straight to the output (no file dialog)
            with mock.patch(
                "ribbon_studio.ui.main_window.filedialog.asksaveasfilename"
            ) as no_dialog:
                self.assertTrue(studio.on_save())
            no_dialog.assert_not_called()
            self.assertFalse(studio.is_dirty())
            self.assertEqual(doc_state(studio), "Saved")

            self.assertTrue(os.path.exists(out_file))
            pkg = read_office_package(out_file)
            self.assertEqual(pkg.xml_path, CUSTOM_UI_14_PATH)
            self.assertEqual(pkg.custom_images.get("companyMark"), png_bytes)

            # Edit -> dirty title/status; plain Save rewrites the same output without asking again
            studio.selected_node = btn
            studio.assign_macro(studio.selected_node, "RunCompanyJobV2")
            self.assertTrue(studio.is_dirty())
            self.assertTrue(studio.title().startswith("• template.xlsm"))
            self.assertEqual(doc_state(studio), "Unsaved")
            with mock.patch(
                "ribbon_studio.ui.main_window.filedialog.asksaveasfilename"
            ) as ask_again, mock.patch("ribbon_studio.ui.main_window.messagebox.askyesno") as no_prompt:
                self.assertTrue(studio.on_save())
            ask_again.assert_not_called()
            no_prompt.assert_not_called()
            self.assertIn("RunCompanyJobV2", read_office_package(out_file).xml_content)
            self.assertFalse(studio.title().startswith("•"))

            # Save As is available on the studio
            self.assertTrue(hasattr(studio, "on_save_as"))

            # Reset model completely, then load back from the saved output
            studio.ribbon_model = RibbonNode("root", "customUI")
            studio.custom_icons.clear()
            with mock.patch("ribbon_studio.ui.main_window.messagebox.showinfo"):
                studio.load_office_file(out_file)

            # Previous working copy discarded; output follows the opened document
            self.assertEqual(
                studio.output_path, out_file
            )
            self.assertEqual(doc_state(studio), "")
            self.assertFalse(studio.is_dirty())
            self.assertIsNone(studio.vba_snapshot)
            self.assertIn("companyMark", studio.custom_icons)
            loaded_btn = next(n for n in studio._node_map.values() if n.node_type == "button")
            self.assertEqual(loaded_btn.attributes.get("onAction"), "RunCompanyJobV2")

            # Remove UI cancels cleanly when user clicks No on confirmation prompt
            with mock.patch(
                "ribbon_studio.ui.main_window.messagebox.askyesno", return_value=False
            ) as mock_ask_no:
                studio.on_remove_custom_ui()
            mock_ask_no.assert_called_once()
            self.assertTrue(studio.xml_pane.get_text().strip())

            # Remove UI (in memory) + Save writes the output without any customUI
            cleaned_file = studio.output_path
            with mock.patch(
                "ribbon_studio.ui.main_window.messagebox.askyesno", return_value=True
            ) as mock_ask_yes:
                studio.on_remove_custom_ui()
                self.assertEqual(studio.xml_pane.get_text().strip(), "")
                self.assertEqual(studio.custom_icons, {})
                self.assertTrue(studio.is_dirty())
                self.assertTrue(studio.on_save())
            self.assertEqual(mock_ask_yes.call_count, 2)  # confirm removal + confirm empty save
            self.assertIsNone(read_office_package(cleaned_file).xml_path)
            self.assertEqual(status_line(studio), f"Saved: {os.path.basename(cleaned_file)}")

    def test_vba_com_ui_panes_dialogs_and_context_menu(self) -> None:
        studio = self.studio
        snap = _sample_com_snapshot()

        # 1. Macro Manager: Control ID dropdown -> Sub dropdown (file VBA only) -> code block
        studio._on_vba_snapshot_updated(snap)
        btn = next(n for n in studio._node_map.values() if n.node_type == "button")
        studio.selected_node = btn
        studio.on_ctx_open_macro_manager()
        mgr = studio._macro_manager
        self.assertIsInstance(mgr, MacroManagerDialog)
        self.assertFalse(hasattr(mgr, "tree"))  # no procedure table any more
        for gone in ("var_callable_only", "var_prefix_module", "var_update_sig"):
            self.assertFalse(hasattr(mgr, gone), gone)
        self.assertIs(mgr._node, btn)
        self.assertEqual(str(mgr.txt_code.cget("state")), "disabled")
        self.assertEqual(str(mgr.cbo_sub.cget("state")), "readonly")  # pure dropdown
        # Control dropdown lists IDs only; the line under it is the label
        self.assertEqual(
            list(mgr.cbo_control["values"]), [n.node_id for n in mgr._controls]
        )
        self.assertEqual(
            [n.node_type for n in mgr._controls], ["button", "dropDown", "editBox"]
        )
        self.assertEqual(mgr.cbo_control.get(), btn.node_id)
        self.assertEqual(mgr.lbl_ctrl_id.cget("text"), btn.node_id)
        self.assertEqual(mgr.lbl_ctrl_label.cget("text"), btn.label)
        # No link marker between the dropdowns any more; Assign sits right of the Sub dropdown
        self.assertFalse(hasattr(mgr, "lbl_link"))
        self.assertFalse(hasattr(mgr, "lbl_link_text"))
        self.assertEqual(int(mgr.btn_assign.grid_info()["row"]), 1)
        self.assertEqual(int(mgr.btn_assign.grid_info()["column"]), 2)
        self.assertEqual(int(mgr.btn_clear.grid_info()["row"]), 2)
        self.assertEqual(mgr.btn_clear.cget("text"), "Clear Macro")
        # Every Sub of a standard module (Private too); a name in two modules gets its prefix
        self.assertEqual(
            list(mgr.cbo_sub["values"]),
            ["OnExportCsv", "modExtra.DuplicateRun", "InternalHelper", "modRibbon.DuplicateRun"],
        )

        # The control's macro is not in the file VBA: shown with a stub, nothing to assign
        self.assertEqual(mgr.cbo_sub.get(), btn.attributes["onAction"])
        self.assertEqual(mgr.lbl_badge.cget("text"), "Not in file VBA")
        self.assertIn("(control As IRibbonControl)", mgr.txt_code.get("1.0", "end-1c"))
        self.assertEqual(str(mgr.btn_assign.cget("state")), "disabled")
        self.assertEqual(mgr.lbl_macro_state.cget("text"), "not in file VBA")
        self.assertEqual(mgr.lbl_macro_name.cget("text"), btn.attributes["onAction"])
        self.assertEqual(mgr.lbl_macro_name.cget("fg"), config.C_DANGER)

        # Type-ahead: a letter jumps to the next Sub starting with it (keys go to the focus)
        studio.deiconify()
        mgr.update()
        mgr.cbo_sub.focus_force()
        mgr.update()
        mgr.cbo_sub.event_generate("<KeyPress>", keysym="m")
        self.assertEqual(mgr.cbo_sub.get(), "modExtra.DuplicateRun")
        mgr.cbo_sub.event_generate("<KeyPress>", keysym="m")
        self.assertEqual(mgr.cbo_sub.get(), "modRibbon.DuplicateRun")

        # Picking a Sub shows its whole module with the Sub highlighted
        mgr.cbo_sub.set("OnExportCsv")
        mgr._show_code()
        self.assertIn("Sub DuplicateRun()", mgr.txt_code.get("1.0", "end-1c"))
        focus = mgr.txt_code.tag_ranges("sub_focus")
        self.assertIn("Public Sub OnExportCsv", mgr.txt_code.get(*focus))
        self.assertNotIn("DuplicateRun", mgr.txt_code.get(*focus))
        # Same band colour as the XML Editor's tree-selected element; no Copy button (the
        # read-only block is selectable, Ctrl+C copies)
        self.assertEqual(mgr.txt_code.tag_cget("sub_focus", "background"), config.C_CODE_FOCUS_BG)
        self.assertEqual(
            studio.txt_xml.tag_cget("xml_active_node", "background"), config.C_CODE_FOCUS_BG
        )
        self.assertFalse(hasattr(mgr, "btn_copy"))
        self.assertEqual(mgr.lbl_badge.cget("text"), f"Signature OK for {btn.node_id}")
        # Info row still describes the control's CURRENT macro until Assign
        self.assertEqual(mgr.lbl_macro_state.cget("text"), "not in file VBA")
        self.assertEqual(str(mgr.btn_assign.cget("state")), "normal")
        mgr._on_assign()  # compatible signature: assigned straight away
        self.assertEqual(btn.attributes.get("onAction"), "OnExportCsv")
        self.assertEqual(mgr.lbl_macro_state.cget("text"), "linked")
        # Both ticks are the same UIIconVault vector icon (no Unicode glyphs), same font
        ok_icon = str(studio.tree_icons["macro_ok"])
        self.assertEqual(str(mgr.lbl_macro_state.cget("image")), ok_icon)
        self.assertEqual(str(mgr.lbl_badge.cget("image")), ok_icon)
        self.assertEqual(str(mgr.lbl_badge.cget("font")), str(mgr.lbl_macro_state.cget("font")))
        # The hint row below Clear Macro is completely removed
        self.assertFalse(hasattr(mgr, "lbl_hint"))
        self.assertFalse(hasattr(mgr, "_hint_sep"))
        self.assertEqual(mgr.lbl_macro_name.cget("text"), "OnExportCsv")
        self.assertEqual(mgr.lbl_macro_name.cget("fg"), config.C_SUCCESS)
        self.assertIn('onAction="OnExportCsv"', studio.xml_pane.get_text())
        # both dropdowns sit in equal-width columns
        self.assertEqual(
            mgr.cbo_control.master.grid_columnconfigure(0)["uniform"],
            mgr.cbo_control.master.grid_columnconfigure(1)["uniform"],
        )

        # Switching control loads its macro and selects it in the tree
        dd = next(n for n in mgr._controls if n.node_type == "dropDown")
        mgr.cbo_control.current(mgr._controls.index(dd))
        mgr._on_control_selected()
        self.assertEqual(mgr.cbo_sub.get(), dd.attributes.get("onAction"))
        self.assertIs(studio.selected_node, dd)
        self.assertIn("id As String, index As Integer", mgr.txt_code.get("1.0", "end-1c"))

        # A Sub already called by a control of another kind cannot be shared (signatures differ)
        before = dd.attributes.get("onAction")
        mgr.cbo_sub.set("OnExportCsv")
        mgr._show_code()
        self.assertEqual(mgr.lbl_badge.cget("text"), f"Also called by {btn.node_id}")
        self.assertEqual(str(mgr.btn_assign.cget("state")), "disabled")
        mgr._on_assign()  # guarded even if invoked directly
        self.assertEqual(dd.attributes.get("onAction"), before)
        self.assertIsNone(mgr._pending)
        self.assertIn(f"also called by {btn.node_id}", mgr.lbl_status.cget("text"))

        # Clear removes the macro; every macro control stays listed (no "Unassigned only" filter)
        self.assertFalse(hasattr(mgr, "var_unassigned_only"))
        eb = next(n for n in mgr._controls if n.node_type == "editBox")
        mgr.cbo_control.current(mgr._controls.index(eb))
        mgr._on_control_selected()
        _ask = "ribbon_studio.ui.main_window.messagebox.askyesno"
        with mock.patch(_ask, return_value=False) as ask_no:  # No: macro is kept
            mgr._on_clear()
        ask_no.assert_called_once()
        self.assertIs(ask_no.call_args.kwargs["parent"], mgr)  # dialog sits on the popup
        self.assertIn(eb.attributes["onChange"], ask_no.call_args.args[1])
        self.assertIn("onChange", eb.attributes)
        with mock.patch(_ask, return_value=True):  # Yes: macro removed
            mgr._on_clear()
        self.assertNotIn("onChange", eb.attributes)
        self.assertEqual(mgr.lbl_macro_state.cget("text"), "none")
        self.assertEqual(mgr.lbl_macro_name.cget("text"), "")
        self.assertEqual(str(mgr.btn_clear.cget("state")), "disabled")
        mgr.refresh()
        self.assertEqual(len(mgr._controls), 3)

        # Clicking a spot that takes no focus (label, code block) releases a dropdown's focus
        studio.deiconify()
        mgr.update()
        for combo in (mgr.cbo_sub, mgr.cbo_control):
            combo.focus_force()
            combo.selection_range(0, "end")
            mgr.update()
            self.assertIs(mgr.focus_get(), combo)
            for spot in (mgr.lbl_code_title, mgr.txt_code):
                combo.focus_force()
                mgr.update()
                spot.event_generate("<ButtonPress-1>", x=5, y=5)
                spot.event_generate("<ButtonRelease-1>", x=5, y=5)
                mgr.update()
                self.assertIsNot(mgr.focus_get(), combo, str(spot))
            self.assertFalse(combo.selection_present())

        # The right-click entry reuses the one window and selects that control
        studio.selected_node = btn
        studio.on_ctx_open_macro_manager()
        self.assertIs(studio._macro_manager, mgr)
        self.assertIs(mgr._node, btn)

        # Without a Sub list (no COM snapshot): Assign is off and lbl_vba (below file name) shows status
        studio.vba_snapshot = None
        mgr.refresh()
        self.assertEqual(list(mgr.cbo_sub["values"]), [])
        self.assertEqual(str(mgr.btn_assign.cget("state")), "disabled")
        self.assertIn("Enter Macro Name", mgr.lbl_vba.cget("text"))
        mgr.destroy()

        # Manual name entry lives in the row menu (Macro > Enter Macro Name...)
        studio.selected_node = btn
        with mock.patch(
            "ribbon_studio.ui.main_window.prompt_text_dialog", return_value="QuickEnteredSub"
        ):
            studio.on_ctx_enter_macro()
        self.assertEqual(btn.attributes.get("onAction"), "QuickEnteredSub")

        # 2. Rescan without a document: pick the file, read its VBA via COM
        with tempfile.TemporaryDirectory() as tmp:
            scan_xlsm = os.path.join(tmp, "auto_scan.xlsm")
            with open(scan_xlsm, "wb") as f:
                f.write(b"x")
            studio.vba_snapshot = None
            studio.open_macro_manager()
            mgr = studio._macro_manager
            self.assertIn("no document open", mgr.lbl_source.cget("text"))

            with mock.patch(
                "ribbon_studio.ui.main_window.filedialog.askopenfilename", return_value=scan_xlsm
            ), mock.patch(
                "ribbon_studio.ui.main_window.read_vba_project_com",
                side_effect=_sample_com_snapshot,
            ):
                mgr.btn_scan.invoke()
                for _ in range(150):
                    studio.update()
                    if studio.vba_snapshot is not None:
                        break
                    time.sleep(0.01)
            self.assertIsNotNone(studio._get_cached_vba_snapshot_for_active_file())
            self.assertIn("auto_scan.xlsm", mgr.lbl_source.cget("text"))
            self.assertIn("2 module(s)", mgr.lbl_vba.cget("text"))
            self.assertEqual(len(mgr.cbo_sub["values"]), 4)  # Private Subs included

            # Async COM error -> categorized warning + header state
            with mock.patch(
                "ribbon_studio.ui.main_window.read_vba_project_com",
                side_effect=VbaTrustAccessError("Trust Center off"),
            ), mock.patch("ribbon_studio.ui.dialogs.messagebox.showwarning") as warn_spy:
                mgr.btn_scan.invoke()
                for _ in range(150):
                    studio.update()
                    if warn_spy.called:
                        break
                    time.sleep(0.01)
            self.assertTrue(warn_spy.called)
            self.assertIn("Trust Blocked", mgr.lbl_vba.cget("text"))
            mgr.destroy()

        # 3. Context menu across node types & 3-choice Macro cascade inspection
        with mock.patch.object(tk.Menu, "tk_popup"):
            for target_type in ("tab", "group", "button", "dropDown", "editBox"):
                target_node = next(
                    n for n in studio._node_map.values() if n.node_type == target_type
                )
                iid = studio._item_map[target_node]
                studio.tree.see(iid)
                studio.update_idletasks()
                bbox = studio.tree.bbox(iid)
                if bbox:
                    evt = types.SimpleNamespace(y=bbox[1] + 2, x_root=100, y_root=100)
                    show_tree_context_menu(studio, evt)

        created_menus: list[tk.Menu] = []
        orig_menu_init = tk.Menu.__init__

        def _spy_menu_init(menu_self, *args, **kwargs):
            orig_menu_init(menu_self, *args, **kwargs)
            created_menus.append(menu_self)

        btn.attributes["onAction"] = "QuickEnteredSub"
        iid_btn = studio._item_map[btn]
        studio.tree.see(iid_btn)
        studio.update_idletasks()
        bbox_btn = studio.tree.bbox(iid_btn)
        self.assertTrue(bbox_btn)
        with mock.patch.object(tk.Menu, "__init__", _spy_menu_init), mock.patch.object(
            tk.Menu, "tk_popup"
        ):
            show_tree_context_menu(
                studio, types.SimpleNamespace(y=bbox_btn[1] + 2, x_root=100, y_root=100)
            )
        root_menu = created_menus[0]
        macro_idx = next(
            i
            for i in range((root_menu.index("end") or -1) + 1)
            if root_menu.type(i) == "cascade"
            and root_menu.entrycget(i, "label").startswith("Macro:")
        )
        self.assertEqual(root_menu.entrycget(macro_idx, "label"), "Macro: QuickEnteredSub")
        macro_sub = root_menu.nametowidget(root_menu.entrycget(macro_idx, "menu"))
        self.assertEqual(
            [
                macro_sub.entrycget(i, "label")
                for i in range(macro_sub.index("end") + 1)
                if macro_sub.type(i) != "separator"
            ],
            ["Assign from VBA...", "Enter Macro Name...", "Clear Macro (QuickEnteredSub)"],
        )
        with mock.patch.object(studio, "open_macro_manager") as open_mgr:
            macro_sub.invoke(0)
        open_mgr.assert_called_once_with(btn)
        with mock.patch(
            "ribbon_studio.ui.main_window.prompt_text_dialog", return_value="TypedByHand"
        ):
            macro_sub.invoke(1)
        self.assertEqual(btn.attributes.get("onAction"), "TypedByHand")
        _ask = "ribbon_studio.ui.main_window.messagebox.askyesno"
        with mock.patch(_ask, return_value=False) as ask_no:  # right-click Clear asks first
            macro_sub.invoke(3)
        ask_no.assert_called_once()
        self.assertEqual(btn.attributes.get("onAction"), "TypedByHand")
        with mock.patch(_ask, return_value=True):
            macro_sub.invoke(3)
        self.assertNotIn("onAction", btn.attributes)
        btn.attributes["onAction"] = "QuickEnteredSub"

        # Top-level menu order & merged Change Icon (no standalone Icon Size cascade)
        root_labels = [
            root_menu.entrycget(i, "label")
            for i in range((root_menu.index("end") or -1) + 1)
            if root_menu.type(i) != "separator"
        ]
        self.assertEqual(
            root_labels,
            [
                "Rename Label...",
                "Macro: QuickEnteredSub",
                "Change Icon",
                "Display Options",
                "Edit Supertip (Tooltip)...",
                "Change XML ID...",
                "Move Up",
                "Move Down",
                "Jump to Line in XML Editor",
                "Delete",
            ],
        )

        # Display Options submenu uses custom vector check_on / check_off icons cleanly
        disp_idx = next(
            i
            for i in range((root_menu.index("end") or -1) + 1)
            if root_menu.type(i) == "cascade"
            and root_menu.entrycget(i, "label") == "Display Options"
        )
        disp_sub = root_menu.nametowidget(root_menu.entrycget(disp_idx, "menu"))
        self.assertEqual(disp_sub.type(0), "command")
        self.assertEqual(disp_sub.entrycget(0, "label"), "Show Label")
        self.assertEqual(str(disp_sub.entrycget(0, "image")), str(studio.ui_icons["check_on"]))
        self.assertEqual(disp_sub.type(1), "command")
        self.assertEqual(disp_sub.entrycget(1, "label"), "Show Icon")
        self.assertEqual(str(disp_sub.entrycget(1, "image")), str(studio.ui_icons["check_on"]))

        # 4. Auxiliary dialogs construct & confirm cleanly

        icon_picked: list[str] = []
        d_ico = IconPickerDialog(studio, "Filter", on_select=lambda v: icon_picked.append(v))
        d_ico.update_idletasks()
        d_ico._on_ok()
        self.assertEqual(icon_picked, ["Filter"])

        # Custom free-form imageMso entry inside IconPickerDialog & via prompt dialog
        icon_custom: list[str] = []
        d_ico_free = IconPickerDialog(
            studio, "CustomMsoNotInPreset", on_select=lambda v: icon_custom.append(v)
        )
        d_ico_free.update_idletasks()
        d_ico_free._on_ok()
        self.assertEqual(icon_custom, ["CustomMsoNotInPreset"])

        studio.selected_node = btn
        with mock.patch(
            "ribbon_studio.ui.main_window.prompt_text_dialog", return_value="PivotTableInsert"
        ):
            studio.on_ctx_enter_icon_mso()
        self.assertEqual(btn.attributes.get("imageMso"), "PivotTableInsert")

        # Verify flat styles on Treeview.Heading & FlatCombo TCombobox + FlatDropdownMenu
        from tkinter import ttk as _ttk

        st = _ttk.Style(studio)
        self.assertEqual(str(st.lookup("Treeview.Heading", "relief")), "flat")
        layout_str = str(st.layout("TCombobox"))
        self.assertIn("FlatCombo.border", layout_str)
        self.assertIn("FlatCombo.downarrow", layout_str)
        for cbo_state in [("readonly",), ("readonly", "focus"), ("pressed", "focus", "readonly")]:
            fg = studio.tk.call("ttk::style", "lookup", "TCombobox", "-foreground", cbo_state)
            bg = studio.tk.call("ttk::style", "lookup", "TCombobox", "-fieldbackground", cbo_state)
            self.assertNotEqual(fg, bg)

        # Open FlatDropdownMenu for the Macro Manager Control combobox -> pressed, hover, select
        mgr = MacroManagerDialog(studio)
        mgr.update()
        dm = mgr._dropdown
        dm.popup_for_combobox(mgr.cbo_control)
        mgr.update()
        self.assertTrue(dm.winfo_ismapped())
        self.assertIn("pressed", mgr.cbo_control.state())
        self.assertGreaterEqual(dm.index("end"), 1)
        first_item = dm._items[0][1]
        first_item.event_generate("<Enter>")
        mgr.update()
        self.assertEqual(str(first_item.cget("bg")), "#cbeafe")
        first_item.event_generate("<ButtonRelease-1>")
        mgr.update()
        self.assertFalse(dm.winfo_ismapped())
        self.assertNotIn("pressed", mgr.cbo_control.state())
        self.assertEqual(mgr.cbo_control.current(), 0)
        mgr.destroy()

        icon_cascade_idx = next(
            i
            for i in range((root_menu.index("end") or -1) + 1)
            if root_menu.type(i) == "cascade" and root_menu.entrycget(i, "label") == "Change Icon"
        )
        icon_sub = root_menu.nametowidget(root_menu.entrycget(icon_cascade_idx, "menu"))
        icon_sub_labels = [
            icon_sub.entrycget(i, "label")
            for i in range((icon_sub.index("end") or -1) + 1)
            if icon_sub.type(i) == "command"
        ]
        self.assertIn("Enter imageMso Name...", icon_sub_labels)
        self.assertIn("Large (Big Icon)", icon_sub_labels)
        self.assertIn("Normal (Small Icon)", icon_sub_labels)
        large_idx = next(
            i
            for i in range((icon_sub.index("end") or -1) + 1)
            if icon_sub.type(i) == "command" and icon_sub.entrycget(i, "label") == "Large (Big Icon)"
        )
        normal_idx = next(
            i
            for i in range((icon_sub.index("end") or -1) + 1)
            if icon_sub.type(i) == "command" and icon_sub.entrycget(i, "label") == "Normal (Small Icon)"
        )
        self.assertEqual(str(icon_sub.entrycget(large_idx, "image")), str(studio.ui_icons["radio_on"]))
        self.assertEqual(
            str(icon_sub.entrycget(normal_idx, "image")), str(studio.ui_icons["radio_off"])
        )

        # Custom tab menu: Position ▸ (no Tab Mode switch); built-in tab menu: no Rename / ID /
        # Position, "Remove from Design" instead of Delete
        tab_node = next(n for n in studio._node_map.values() if n.node_type == "tab")
        iid_tab = studio._item_map[tab_node]
        studio.tree.see(iid_tab)
        studio.update_idletasks()
        bbox_tab = studio.tree.bbox(iid_tab)

        def _tab_menu_labels():
            created_menus.clear()
            with mock.patch.object(tk.Menu, "__init__", _spy_menu_init), mock.patch.object(
                tk.Menu, "tk_popup"
            ):
                show_tree_context_menu(
                    studio, types.SimpleNamespace(y=bbox_tab[1] + 2, x_root=100, y_root=100)
                )
            root_m = created_menus[0]
            return root_m, [
                root_m.entrycget(i, "label")
                for i in range((root_m.index("end") or -1) + 1)
                if root_m.type(i) != "separator"
            ]

        tab_node.attributes["insertAfterMso"] = "TabData"
        tab_root, labels = _tab_menu_labels()
        self.assertNotIn("Tab Mode (Custom / Built-in)", labels)
        for wanted in ("Rename Label...", "Add Group inside Tab", "New Custom Tab (after this one)...",
                       "Position", "Change Tab ID...", "Delete"):
            self.assertIn(wanted, labels)
        pos_idx = labels.index("Position")
        pos_sub = tab_root.nametowidget(
            tab_root.entrycget(
                next(i for i in range(tab_root.index("end") + 1)
                     if tab_root.type(i) == "cascade" and tab_root.entrycget(i, "label") == "Position"),
                "menu",
            )
        )
        self.assertEqual(pos_sub.entrycget(0, "label"), "After")
        after_sub = pos_sub.nametowidget(pos_sub.entrycget(0, "menu"))
        data_idx = next(
            i for i in range(after_sub.index("end") + 1)
            if after_sub.type(i) == "command" and "(TabData)" in after_sub.entrycget(i, "label")
        )
        self.assertEqual(str(after_sub.entrycget(data_idx, "image")), str(studio.ui_icons["radio_on"]))
        self.assertGreater(pos_idx, 0)
        tab_node.attributes.pop("insertAfterMso", None)

        tab_node.attributes["idMso"] = "TabHome"
        _root_b, labels_b = _tab_menu_labels()
        for gone in ("Rename Label...", "Position", "Change Tab ID...", "New Custom Tab (after this one)...", "Delete"):
            self.assertNotIn(gone, labels_b)
        self.assertIn("Add Group inside Tab", labels_b)
        self.assertIn("Remove from Design", labels_b)
        tab_node.attributes.pop("idMso", None)

        # Macro Manager keeps Assign and Close visible at its minimum size
        studio.deiconify()  # the window is transient: it maps only with a visible studio
        dlg_shrink = MacroManagerDialog(studio)
        dlg_shrink.geometry("640x460")
        dlg_shrink.update()
        dlg_bottom = dlg_shrink.winfo_rooty() + dlg_shrink.winfo_height()
        for pinned in (dlg_shrink.btn_assign, dlg_shrink.btn_close):
            self.assertLessEqual(pinned.winfo_rooty() + pinned.winfo_height(), dlg_bottom)
        self.assertEqual(dlg_shrink.btn_assign.cget("bg"), config.C_BTN_NORMAL_BG)
        self.assertEqual(dlg_shrink.btn_assign.cget("fg"), config.C_BTN_NORMAL_FG)
        dlg_shrink.destroy()

        dd_node = next(n for n in studio._node_map.values() if n.node_type == "dropDown")
        d_dd = DropdownItemsDialog(studio, dd_node)
        d_dd.update_idletasks()
        d_dd.listbox.selection_set(0)
        d_dd.on_delete_item()
        d_dd.destroy()

        d_mgr = CustomIconManagerDialog(studio)
        d_mgr.update_idletasks()
        d_mgr.destroy()

    def test_flat_tab_bar_uniform_sizing_calm_focus_and_sync(self) -> None:
        from tkinter import ttk as _ttk

        studio = self.studio
        studio.geometry("1280x760+40+40")
        studio.deiconify()
        studio.update()

        # Verify left GUI card and right XML card share identical outer gaps and top alignment
        lp, tc = studio.left_pane, studio.tree.master
        rp, xp = studio.right_pane, studio.xml_pane
        self.assertEqual(tc.winfo_rootx() - lp.winfo_rootx(), xp.winfo_rootx() - rp.winfo_rootx())
        self.assertEqual(
            (lp.winfo_rootx() + lp.winfo_width()) - (tc.winfo_rootx() + tc.winfo_width()),
            (rp.winfo_rootx() + rp.winfo_width()) - (xp.winfo_rootx() + xp.winfo_width()),
        )
        self.assertEqual(
            (lp.winfo_rooty() + lp.winfo_height()) - (tc.winfo_rooty() + tc.winfo_height()),
            (rp.winfo_rooty() + rp.winfo_height()) - (xp.winfo_rooty() + xp.winfo_height()),
        )
        self.assertEqual(studio.tree.master.winfo_rooty(), studio.xml_pane.winfo_rooty())

        # Native menu bar holds File / Edit / Insert / XML / Tools; no inline Explorer toolbar
        self.assertTrue(hasattr(studio, "menubar"))
        for gone in (
            "explorer_bar",
            "explorer_toolbar",
            "sample_btn",
            "btn_tree_rename",
            "btn_tree_move_up",
            "btn_tree_move_down",
            "btn_tree_delete",
            "btn_remove_ui",
            "btn_header_add_tab",
            "left_tab_bar",
            "btn_save_as",
        ):
            self.assertFalse(hasattr(studio, gone), gone)

        item_layout = str(_ttk.Style(studio).layout("Treeview.Item"))
        self.assertIn("RibbonTree.indicator", item_layout)

        # Icons & Macros shims stay disabled until a document is open
        self.assertEqual(str(studio.btn_custom_icons.cget("state")), "disabled")
        self.assertEqual(str(studio.btn_macros.cget("state")), "disabled")
        doc_dir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, doc_dir, True)
        doc_path = os.path.join(doc_dir, "toolbar.xlsm")
        _create_blank_xlsm(doc_path)
        self.assertTrue(studio._attach_document(doc_path))
        self.assertEqual(str(studio.btn_custom_icons.cget("state")), "normal")
        self.assertEqual(str(studio.btn_macros.cget("state")), "normal")

        tabs_before = len(studio.ribbon_model.children)
        with answer_add_dialogs("Reports"):
            studio.on_add_tab()  # from the file row's right-click / ⋯ menu
        self.assertEqual(len(studio.ribbon_model.children), tabs_before + 1)
        new_tab = studio.ribbon_model.children[-1]
        self.assertEqual((new_tab.node_id, new_tab.label), ("tab_Reports", "Reports"))
        self.assertEqual(new_tab.children, [])  # no Group is added for you
        self.assertIs(studio.selected_node, new_tab)
        hint_rows = studio.tree.get_children(studio._item_map[new_tab])
        self.assertEqual(len(hint_rows), 1)
        self.assertIn("Add Group inside Tab", studio.tree.item(hint_rows[0], "text"))
        with answer_add_dialogs("Export", "Import"):
            studio.on_add_group()  # groups come from the tab's right-click menu
            studio.select_node_in_tree(new_tab)
            studio.on_add_group()
        self.assertEqual([g.node_id for g in new_tab.children], ["grp_Export", "grp_Import"])
        self.assertIn(
            "Insert Control",
            studio.tree.item(studio.tree.get_children(studio._item_map[new_tab.children[0]])[0], "text"),
        )

        # Rename changes the label only; the ID made from the old label is pointed out
        studio.select_node_in_tree(new_tab.children[0])
        with mock.patch("ribbon_studio.ui.main_window.prompt_text_dialog", return_value="Export All"):
            studio.on_ctx_rename()
        self.assertEqual(new_tab.children[0].node_id, "grp_Export")
        self.assertIn("XML ID is still 'grp_Export'", status_line(studio))
        # Change XML ID refuses an ID that is already used
        with mock.patch(
            "ribbon_studio.ui.main_window.prompt_text_dialog", return_value="grp_Import"
        ), mock.patch("ribbon_studio.ui.main_window.messagebox.showwarning") as warn_dup:
            studio.on_ctx_change_id()
        warn_dup.assert_called_once()
        self.assertEqual(new_tab.children[0].node_id, "grp_Export")

        # Rename / Move / Delete: row menu actions (also F2, Alt+Up/Down, Del)
        with mock.patch("ribbon_studio.ui.main_window.prompt_text_dialog", return_value="RenamedTab"):
            studio.select_node_in_tree(new_tab)
            studio.on_ctx_rename()
        self.assertEqual(new_tab.label, "RenamedTab")

        studio.select_node_in_tree(new_tab)
        idx_before = studio.ribbon_model.children.index(new_tab)
        studio.on_move_up()
        self.assertEqual(studio.ribbon_model.children.index(new_tab), idx_before - 1)
        studio.on_move_down()
        self.assertEqual(studio.ribbon_model.children.index(new_tab), idx_before)

        with mock.patch("ribbon_studio.ui.main_window.messagebox.askyesno", return_value=True):
            studio.select_node_in_tree(new_tab)
            studio.on_ctx_delete()
        self.assertNotIn(new_tab, studio.ribbon_model.children)

        # Floating Live Preview opens & closes cleanly
        studio.open_live_preview()
        self.assertEqual(studio.notebook.select(), studio.tab_preview)
        studio.notebook.select(studio.tab_xml)
        self.assertEqual(studio.notebook.select(), studio.tab_xml)

    def test_comprehensive_workflows_shortcuts_and_edge_cases(self) -> None:
        studio = self.studio

        # 1. Multi-tab/group creation & post-delete creation maintain globally unique IDs + auto-select
        with answer_add_dialogs(
            "Tab Two", "Group A", "Run A", "Pick A", "Input A", "Menu A", "Check A", "Toggle A"
        ):
            studio.on_add_tab()
            tab2 = studio.selected_node
            self.assertEqual(tab2.node_type, "tab")
            studio.on_add_group()
            grp_a = studio.selected_node
            self.assertEqual(grp_a.node_type, "group")

            studio.on_add_button()
            btn_a1 = studio.selected_node
            studio.on_add_dropdown()
            dd_a = studio.selected_node
            studio.on_add_editbox()
            eb_a = studio.selected_node
            studio.on_add_separator()
            sep_a = studio.selected_node
            studio.on_add_menu()
            menu_a = studio.selected_node
            studio.on_add_special_control("checkBox")
            chk_a = studio.selected_node
            studio.on_add_special_control("toggleButton")
            tgl_a = studio.selected_node
        for expected_parent, node in (
            (grp_a, btn_a1),
            (grp_a, dd_a),
            (grp_a, eb_a),
            (grp_a, sep_a),
            (grp_a, menu_a),
            (grp_a, chk_a),
            (grp_a, tgl_a),
        ):
            self.assertIs(node.parent, expected_parent)

        studio.select_node_in_tree(tab2)
        with answer_add_dialogs("Group B", "Same", "Same"):
            studio.on_add_group()
            grp_b = studio.selected_node
            studio.on_add_button()
            btn_b1 = studio.selected_node
            studio.on_add_button()
            btn_b2 = studio.selected_node
        self.assertEqual((btn_b1.node_id, btn_b2.node_id), ("btn_Same", "btn_Same_2"))
        with mock.patch("ribbon_studio.ui.main_window.messagebox.askyesno", return_value=True):
            studio.select_node_in_tree(btn_b1)
            studio.on_ctx_delete()
        studio.select_node_in_tree(btn_b2)
        with answer_add_dialogs("Same"):
            studio.on_add_button()
        btn_b3 = studio.selected_node
        self.assertNotEqual(btn_b3.node_id, btn_b2.node_id)
        self.assertNotEqual(btn_b3.node_id, btn_a1.node_id)

        all_ids: list[str] = []

        def _collect(n: RibbonNode) -> None:
            if n.node_id and n.node_type != "root":
                all_ids.append(n.node_id)
            for c in n.children:
                _collect(c)

        _collect(studio.ribbon_model)
        self.assertEqual(len(all_ids), len(set(all_ids)), f"Duplicate IDs found: {all_ids}")
        self.assertEqual(validate_ribbon_xml(studio.xml_pane.get_text()), [])

        # 2. Live Preview redraws from the XML Editor on every edit while its tab is shown
        studio.register_custom_icon("previewIcon", _make_tiny_png_bytes())
        studio.select_node_in_tree(btn_a1)
        studio.notebook.select(studio.tab_preview)
        with mock.patch.object(
            studio.preview_pane, "update_preview", wraps=studio.preview_pane.update_preview
        ) as preview_spy:
            studio.on_ctx_set_icon_mso("SaveAs")
            studio.on_ctx_set_custom_image("previewIcon")
            studio.on_ctx_toggle_show_label()
            studio.on_ctx_toggle_show_icon()
            studio.on_ctx_remove_icon()
            with mock.patch(
                "ribbon_studio.ui.main_window.prompt_text_dialog", return_value="Run weekly report"
            ):
                studio.on_ctx_set_tooltip()
            studio.assign_macro(studio.selected_node, "WeeklyJob")
        self.assertEqual(preview_spy.call_count, 7)
        drawn = {
            i.key: i
            for t in studio.preview_pane._shown.tabs
            for g in t.groups
            for c in g.columns
            for r in c.rows
            for i in r.items
        }
        self.assertEqual(drawn[btn_a1.node_id].attrs.get("onAction"), "WeeklyJob")
        self.assertEqual(drawn[btn_a1.node_id].attrs.get("supertip"), "Run weekly report")

        # Hidden tab: XML edits do not redraw it (drawn again when the tab is opened)
        studio.notebook.select(studio.tab_xml)
        with mock.patch.object(studio.preview_pane, "update_preview") as hidden_spy:
            studio.assign_macro(btn_a1, "WeeklyJob2")
        hidden_spy.assert_not_called()

        # Clicking a preview element selects its tree node (matched by id)
        studio.select_node_in_tree(tab2)
        before = status_line(studio)
        studio.preview_pane.on_select_key("button", btn_a1.node_id)
        self.assertIs(studio.selected_node, btn_a1)
        self.assertEqual(status_line(studio), before)  # selecting is not an action: no message
        studio.preview_pane.on_select_key("button", "notInTheTree")
        self.assertIn("is not in the Visual Tree", status_line(studio))

        # 3. Treeview keyboard shortcuts, ID edit, tooltip clear & Jump to XML
        studio.geometry("1280x760+40+40")
        studio.deiconify()
        studio.update()
        studio.tree.focus_force()
        studio.select_node_in_tree(btn_a1)
        studio.update()
        with mock.patch(
            "ribbon_studio.ui.main_window.prompt_text_dialog", return_value="ShortcutRenamed"
        ):
            studio.tree.event_generate("<F2>", when="now")
            studio.update()
        self.assertEqual(btn_a1.label, "ShortcutRenamed")

        with mock.patch(
            "ribbon_studio.ui.main_window.prompt_text_dialog", return_value="btn Custom 99"
        ):
            studio.on_ctx_change_id()
        self.assertEqual(btn_a1.node_id, "btnCustom99")

        idx_before = grp_a.children.index(btn_a1)
        studio.tree.event_generate("<Alt-Down>", when="now")
        studio.update()
        self.assertEqual(grp_a.children.index(btn_a1), idx_before + 1)
        studio.tree.event_generate("<Alt-Up>", when="now")
        studio.update()
        self.assertEqual(grp_a.children.index(btn_a1), idx_before)

        with mock.patch("ribbon_studio.ui.main_window.prompt_text_dialog", return_value=""):
            studio.on_ctx_set_tooltip()
        self.assertNotIn("supertip", btn_a1.attributes)

        studio.on_ctx_jump_to_xml()
        self.assertGreater(len(studio.txt_xml.tag_ranges("xml_active_node")), 0)

        with mock.patch("ribbon_studio.ui.main_window.messagebox.askyesno", return_value=True):
            studio.tree.event_generate("<Delete>", when="now")
            studio.update()
        self.assertNotIn(btn_a1, grp_a.children)

        # 4. Positioning (tab or group) and groups in built-in tabs
        studio.select_node_in_tree(tab2)
        studio.on_ctx_set_position("insertAfterMso", "TabHome")
        self.assertEqual(tab2.attributes.get("insertAfterMso"), "TabHome")
        self.assertIn("(After TabHome)", tab2.display_text())
        with mock.patch("ribbon_studio.ui.main_window.prompt_text_dialog", return_value="TabData"):
            studio.on_ctx_set_position_custom("insertBeforeMso")
        self.assertEqual(tab2.attributes.get("insertBeforeMso"), "TabData")
        self.assertNotIn("insertAfterMso", tab2.attributes)
        studio.on_ctx_clear_position()
        self.assertNotIn("insertBeforeMso", tab2.attributes)

        tabs_before = len(studio.ribbon_model.children)
        with answer_add_dialogs(
            {"label": "Home Tools", "tab": "TabHome", "position": ("insertAfterMso", "GroupFont")},
            {"label": "More Home", "tab": "TabHome"},
            {"label": "View Tools", "tab": "TabView", "position": ("insertBeforeMso", "GroupZoom")},
        ):
            studio.on_add_builtin_group()
            home_grp = studio.selected_node
            studio.on_add_builtin_group()  # same built-in tab: its node is reused
            studio.on_add_builtin_group()
        home = home_grp.parent
        self.assertEqual(home.attributes.get("idMso"), "TabHome")
        self.assertEqual(home.display_text(), "Tab: Home [built-in]")
        self.assertEqual([g.node_id for g in home.children], ["grp_HomeTools", "grp_MoreHome"])
        self.assertEqual(home_grp.attributes.get("insertAfterMso"), "GroupFont")
        self.assertEqual(len(studio.ribbon_model.children), tabs_before + 2)
        xml = studio.xml_pane.get_text()
        self.assertIn('<tab idMso="TabHome">', xml)
        self.assertIn('insertAfterMso="GroupFont"', xml)
        self.assertIn('insertBeforeMso="GroupZoom"', xml)
        self.assertNotIn('label="Home"', xml)  # a built-in tab keeps Office's label
        self.assertEqual(validate_ribbon_xml(xml), [])
        # Add Group inside a built-in tab offers its built-in groups as positions
        studio.select_node_in_tree(home)
        with mock.patch(
            "ribbon_studio.ui.main_window.prompt_label_id_dialog", return_value=None
        ) as ask_pos:
            studio.on_add_group()
        self.assertIn(("After Font", ("insertAfterMso", "GroupFont")), ask_pos.call_args.kwargs["positions"])
        # Rename is refused for a built-in tab
        with mock.patch("ribbon_studio.ui.main_window.prompt_text_dialog") as no_prompt:
            studio.on_ctx_rename()
        no_prompt.assert_not_called()
        self.assertEqual(home.label, "Home")

        # 5. DropdownItemsDialog & CustomIconManagerDialog full CRUD flows
        d_items = DropdownItemsDialog(
            studio,
            dd_a,
            on_update=lambda: (studio.refresh_tree_view(), studio.sync_model_to_code()),
        )
        items_before = len(dd_a.children)
        with mock.patch("ribbon_studio.ui.dialogs.prompt_text_dialog", return_value="Dynamic Choice"):
            d_items.on_add_item()
        self.assertEqual(len(dd_a.children), items_before + 1)
        self.assertIn("Dynamic Choice", studio.xml_pane.get_text())
        d_items.listbox.selection_set(len(dd_a.children) - 1)
        d_items.on_delete_item()
        self.assertEqual(len(dd_a.children), items_before)
        d_items.destroy()

        with tempfile.TemporaryDirectory() as tmp:
            png_path = os.path.join(tmp, "brand.png")
            with open(png_path, "wb") as f:
                f.write(_make_tiny_png_bytes())

            d_mgr = CustomIconManagerDialog(studio)
            with mock.patch(
                "ribbon_studio.ui.dialogs.filedialog.askopenfilename", return_value=png_path
            ), mock.patch(
                "ribbon_studio.ui.dialogs.prompt_text_dialog", return_value="brandLogo"
            ), mock.patch("ribbon_studio.ui.dialogs.messagebox.showinfo"):
                d_mgr.on_add_png()
            self.assertIn("brandLogo", studio.custom_icons)

            idx = next(
                i
                for i in range(d_mgr.listbox.size())
                if d_mgr.listbox.get(i).startswith("brandLogo")
            )
            d_mgr.listbox.selection_set(idx)
            with mock.patch("ribbon_studio.ui.dialogs.messagebox.askyesno", return_value=True):
                d_mgr.on_delete_icon()
            self.assertNotIn("brandLogo", studio.custom_icons)
            d_mgr.destroy()

        # 6. Clipboard Copy, XML validation/sync error guards, and missing-file guards
        with mock.patch("ribbon_studio.ui.main_window.messagebox.showinfo"):
            studio.on_copy_xml()
        self.assertEqual(studio.clipboard_get(), studio.xml_pane.get_text())

        model_before_invalid = studio.ribbon_model
        studio.xml_pane.set_text("")
        with mock.patch("ribbon_studio.ui.main_window.messagebox.showwarning") as warn_empty:
            studio.on_sync_xml_to_model()
        warn_empty.assert_called_once()

        studio.xml_pane.set_text("<customUI><ribbon>")
        with mock.patch("ribbon_studio.ui.main_window.messagebox.showerror") as err_syn:
            studio.on_sync_xml_to_model()
        err_syn.assert_called_once()
        self.assertIs(studio.ribbon_model, model_before_invalid)

        dup_xml = (
            '<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">'
            '<ribbon><tabs><tab id="dupId" label="A"><group id="dupId" label="G"/></tab>'
            "</tabs></ribbon></customUI>"
        )
        studio.xml_pane.set_text(dup_xml)
        with mock.patch("ribbon_studio.ui.main_window.messagebox.showerror") as err_val:
            studio.on_validate_xml()
        err_val.assert_called_once()

        self.assertIsNone(studio.work_copy)
        with mock.patch("ribbon_studio.ui.main_window.messagebox.showwarning") as warn_missing:
            self.assertFalse(studio.on_save())
        self.assertEqual(warn_missing.call_count, 1)

        # 7. Hand-written XML documents roundtrip cleanly without an info popup
        for tpl_name, xml_code in ROUNDTRIP_XML.items():
            studio.xml_pane.set_text(xml_code)
            with mock.patch("ribbon_studio.ui.main_window.messagebox.showinfo") as info_spy:
                self.assertTrue(studio._apply_xml_to_model(xml_code), tpl_name)
            info_spy.assert_not_called()
            self.assertEqual(
                validate_ribbon_xml(studio.xml_pane.get_text()),
                [],
                f"Template '{tpl_name}' failed validation",
            )
            studio.on_format_xml()

        # 8. Loading another workbook clears stale custom_icons from previous sessions
        with tempfile.TemporaryDirectory() as tmp:
            blank_xlsm = os.path.join(tmp, "blank.xlsm")
            _create_blank_xlsm(blank_xlsm)

            studio.custom_icons.clear()
            studio.register_custom_icon("cleanLoadedIcon", _make_tiny_png_bytes())
            self.assertTrue(studio._attach_document(blank_xlsm))
            self.assertEqual(studio.output_path, os.path.abspath(blank_xlsm))
            self.assertTrue(studio.on_save())

            studio.register_custom_icon("staleSessionIcon", _make_tiny_png_bytes())
            with mock.patch("ribbon_studio.ui.main_window.messagebox.showinfo"):
                studio.load_office_file(blank_xlsm)
            self.assertEqual(list(studio.custom_icons.keys()), ["cleanLoadedIcon"])

    def test_macro_manager_assign_sub_and_update_signature_workflow(self) -> None:
        studio = self.studio
        studio.deiconify()  # the Macro Manager is transient: it maps with a visible studio
        with tempfile.TemporaryDirectory() as tmp:
            xlsm = os.path.join(tmp, "callbacks.xlsm")
            with open(xlsm, "wb") as f:
                f.write(b"x")
            self.assertTrue(studio._attach_document(xlsm))
            work_path = studio.work_copy.path
            self.assertEqual(os.path.basename(work_path), ".~erd_callbacks.xlsm")

            src_mod = (
                "Public Sub ReadyButton(control As IRibbonControl)\n"
                "End Sub\n\n"
                "Sub LegacyMacro()\n"
                "    MsgBox 42\n"
                "End Sub\n\n"
                "Public Function ComputeValue() As Long\n"
                "    ComputeValue = 1\n"
                "End Function\n"
            )

            def _snap(src: str, path: str = work_path) -> VbaProjectSnapshot:
                return VbaProjectSnapshot(
                    file_path=path,
                    host_app="excel",
                    modules=[
                        VbaModuleInfo(
                            name="modMain",
                            module_type=1,
                            source_code=src,
                            procedures=parse_vba_procedures(src, "modMain", 1),
                        )
                    ],
                    opened_from_active=False,
                )

            update_calls: list[dict] = []

            def fake_update(path, module_name, procedure_name, control_type="button"):
                update_calls.append(
                    {
                        "path": path,
                        "module_name": module_name,
                        "procedure_name": procedure_name,
                        "control_type": control_type,
                    }
                )
                new_decl = "Public Sub LegacyMacro(control As IRibbonControl, pressed As Boolean)"
                return VbaSignatureUpdateResult(
                    snapshot=_snap(src_mod.replace("Sub LegacyMacro()", new_decl), path),
                    module_name=module_name,
                    procedure_name=procedure_name,
                    old_declaration="Sub LegacyMacro()",
                    new_declaration=new_decl,
                    saved_to_disk=True,
                )

            studio._on_vba_snapshot_updated(_snap(src_mod))
            with answer_add_dialogs("Legacy Toggle"):
                studio.on_add_special_control("checkBox")
            chk = studio.selected_node
            first_macro = chk.attributes.get("onAction")
            mgr = MacroManagerDialog(studio, node=chk, update_sig_fn=fake_update)
            studio._macro_manager = mgr
            mgr.update()
            self.assertIn("callbacks.xlsm", mgr.lbl_source.cget("text"))
            self.assertNotIn(".~erd_", mgr.lbl_source.cget("text"))
            self.assertIs(mgr._node, chk)

            # 1. A Function can never be a Ribbon callback: it is not offered at all
            self.assertEqual(list(mgr.cbo_sub["values"]), ["ReadyButton", "LegacyMacro"])

            # 2. LegacyMacro: Before/After preview inside the code block; Cancel writes nothing
            mgr.cbo_sub.set("LegacyMacro")
            mgr._show_code()
            self.assertIn("needs update", mgr.lbl_badge.cget("text"))
            mgr.btn_assign.invoke()
            mgr.update()
            self.assertIsNotNone(mgr._pending)
            self.assertTrue(mgr.preview_bar.winfo_ismapped())
            txt = mgr.txt_code
            self.assertEqual(txt.get(*txt.tag_ranges("sig_old")).strip(), "Sub LegacyMacro()")
            self.assertEqual(
                txt.get(*txt.tag_ranges("sig_new")).strip(),
                "Public Sub LegacyMacro(control As IRibbonControl, pressed As Boolean)",
            )
            self.assertIn("in 'callbacks.xlsm'", mgr.lbl_preview.cget("text"))
            self.assertNotIn("working copy", mgr.lbl_preview.cget("text"))
            self.assertEqual(mgr.lbl_source.cget("text"), "File: callbacks.xlsm")
            self.assertEqual(str(mgr.cbo_sub.cget("state")), "disabled")
            self.assertEqual(str(mgr.btn_assign.cget("state")), "disabled")
            mgr.btn_preview_cancel.invoke()
            mgr.update()
            self.assertIsNone(mgr._pending)
            self.assertFalse(mgr.preview_bar.winfo_ismapped())
            self.assertEqual(update_calls, [])
            self.assertEqual(chk.attributes.get("onAction"), first_macro)

            # 3. Confirm: edits the WORKING COPY in place, assigns, reloads code; window stays
            mgr.btn_assign.invoke()
            with mock.patch(
                "ribbon_studio.ui.main_window.filedialog.asksaveasfilename"
            ) as no_save_as:
                mgr.btn_preview_apply.invoke()
                self.assertTrue(mgr._writing_vba)
                mgr._request_close()  # refused while COM saves the file
                self.assertTrue(mgr.winfo_exists())
                for _ in range(150):
                    studio.update()
                    if not mgr._writing_vba:
                        break
                    time.sleep(0.01)

            no_save_as.assert_not_called()
            self.assertEqual(
                update_calls,
                [
                    {
                        "path": work_path,
                        "module_name": "modMain",
                        "procedure_name": "LegacyMacro",
                        "control_type": "checkBox",
                    }
                ],
            )
            self.assertTrue(mgr.winfo_exists())
            self.assertIsNone(mgr._pending)
            self.assertEqual(chk.attributes.get("onAction"), "LegacyMacro")
            self.assertIn("LegacyMacro", studio.xml_pane.get_text())
            self.assertIn("pressed As Boolean", studio.vba_snapshot.modules[0].source_code)
            self.assertIn("pressed As Boolean", txt.get(*txt.tag_ranges("sub_focus")))
            self.assertIn("Signature OK", mgr.lbl_badge.cget("text"))
            self.assertTrue(status_line(studio).startswith("Updated VBA signature 'LegacyMacro'"))
            # Original stays the active document; VBA edit marks unsaved work; cache still valid
            self.assertEqual(studio.work_copy.source_path, os.path.abspath(xlsm))
            self.assertTrue(studio._vba_dirty and studio.is_dirty())
            self.assertTrue(studio.title().startswith("• callbacks.xlsm"))
            self.assertIs(studio._get_cached_vba_snapshot_for_active_file(), studio.vba_snapshot)
            with open(xlsm, "rb") as f:
                self.assertEqual(f.read(), b"x")

            # An already compatible Sub is assigned straight away (no preview)
            mgr.cbo_sub.set("LegacyMacro")
            mgr.btn_assign.invoke()
            self.assertIsNone(mgr._pending)
            self.assertEqual(len(update_calls), 1)
            mgr.destroy()

    def test_single_top_message_bar_layout_colors_and_tooltips(self) -> None:
        from ribbon_studio.core import VbaModuleInfo, VbaProcedureInfo, VbaProjectSnapshot, VbaTrustAccessError

        studio = self.studio
        studio.geometry("1280x760+40+40")
        studio.deiconify()
        studio.update()

        # 1. No bottom bars; one status line on the window background above the workspace;
        # both panes extend flush to the bottom edge.
        self.assertFalse(hasattr(studio, "status_bar"))
        self.assertFalse(hasattr(studio, "lbl_summary"))
        for gone in ("top_bar", "file_card", "message_bar", "txt_status"):
            self.assertFalse(hasattr(studio, gone), gone)
        self.assertIsInstance(studio.lbl_status, tk.Label)
        self.assertEqual(studio.lbl_status.cget("bg"), config.C_BG_WINDOW)
        self.assertEqual(int(str(studio.lbl_status.cget("highlightthickness"))), 0)
        self.assertLessEqual(
            studio.lbl_status.winfo_y() + studio.lbl_status.winfo_height(), studio.workspace.winfo_y()
        )
        self.assertEqual(
            studio.workspace.winfo_y() + studio.workspace.winfo_height(),
            studio.main_container.winfo_height(),
        )
        self.assertEqual(studio.left_pane.winfo_height(), studio.workspace.winfo_height())
        self.assertEqual(studio.right_pane.winfo_height(), studio.workspace.winfo_height())

        # Selecting a row is not an action: the status line does not change
        studio.set_message("Baseline", level="idle")
        studio.select_node_in_tree(next(n for n in studio._node_map.values() if n.node_type == "button"))
        self.assertEqual(status_line(studio), "Baseline")

        # 2. Live XML editing, syntax error, and clean restore swap semantic text + color;
        # status text stays pure system state (no UI instructions).
        orig_xml = studio.xml_pane.get_text()
        studio.xml_pane.set_text(orig_xml.replace("Run Process", "Run Report"))
        studio._check_live_xml_status()
        self.assertEqual(status_line(studio), "XML modified (not synced to Visual Tree)")
        self.assertEqual(status_color(studio), config.C_XML_ATTR)
        self.assertIn("Save writes the XML Editor content", studio._message_detail)

        studio.xml_pane.set_text("<customUI><broken")
        studio._check_live_xml_status()
        self.assertEqual(status_line(studio), "XML Syntax Error")
        self.assertEqual(status_color(studio), config.C_DANGER)
        self.assertTrue(len(studio._message_detail) > 0)

        studio.xml_pane.set_text(orig_xml)
        studio._check_live_xml_status()
        self.assertEqual(status_line(studio), "XML matches Visual Tree")
        self.assertEqual(status_color(studio), config.C_XML_STRING)

        # 3. Single-status semantic color transitions for actions & VBA COM lifecycle,
        # while VBA tab owns the dynamic VBA COM project/linking summary tooltip.
        studio.set_message("Copied item", level="success")
        self.assertEqual(status_color(studio), config.C_XML_STRING)
        self.assertEqual(studio._message_detail, "")

        snap_missing = VbaProjectSnapshot(
            file_path="C:/Temp/Report.xlsm",
            host_app="excel",
            modules=[
                VbaModuleInfo(
                    name="modMain",
                    module_type=1,
                    source_code="Public Sub Macro_RunProcess()\nEnd Sub\n",
                    procedures=[
                        VbaProcedureInfo(
                            name="Macro_RunProcess",
                            module_name="modMain",
                            module_type=1,
                            kind="Sub",
                            visibility="Public",
                            params="",
                            start_line=1,
                            end_line=2,
                        )
                    ],
                )
            ],
        )
        studio._on_vba_snapshot_updated(snap_missing)
        self.assertEqual(
            status_line(studio),
            "VBA (Excel): 1/3 callbacks linked (2 missing)",
        )
        self.assertEqual(status_color(studio), config.C_XML_ATTR)
        self.assertIn("Missing in VBA:", studio._message_detail)
        self.assertIn("Missing in VBA:", studio.btn_macros._hover_tooltip.resolve_text())

        snap_sig_needed = VbaProjectSnapshot(
            file_path="C:/Temp/Report.xlsm",
            host_app="excel",
            modules=[
                VbaModuleInfo(
                    name="modMain",
                    module_type=1,
                    procedures=[
                        VbaProcedureInfo("Macro_RunProcess", "modMain", 1, "Sub", "Public", "control As IRibbonControl", 1, 2),
                        VbaProcedureInfo("Macro_ChangeFiscalYear", "modMain", 1, "Sub", "Public", "control As IRibbonControl, text As String", 3, 4),
                        VbaProcedureInfo("Macro_SelectRegion", "modMain", 1, "Sub", "Public", "", 5, 6),
                    ],
                )
            ],
        )
        studio._on_vba_snapshot_updated(snap_sig_needed)
        self.assertEqual(
            status_line(studio),
            "VBA (Excel): 3/3 found (1 need sig)",
        )
        self.assertEqual(status_color(studio), config.C_XML_ATTR)
        self.assertIn("Macro_SelectRegion", studio._message_detail)

        snap_all_linked = VbaProjectSnapshot(
            file_path="C:/Temp/Report.xlsm",
            host_app="excel",
            modules=[
                VbaModuleInfo(
                    name="modMain",
                    module_type=1,
                    procedures=[
                        VbaProcedureInfo("Macro_RunProcess", "modMain", 1, "Sub", "Public", "control As IRibbonControl", 1, 2),
                        VbaProcedureInfo("Macro_ChangeFiscalYear", "modMain", 1, "Sub", "Public", "control As IRibbonControl, text As String", 3, 4),
                        VbaProcedureInfo("Macro_SelectRegion", "modMain", 1, "Sub", "Public", "control As IRibbonControl, id As String, index As Integer", 5, 6),
                    ],
                )
            ],
        )
        studio._on_vba_snapshot_updated(snap_all_linked)
        self.assertEqual(
            status_line(studio),
            "VBA (Excel): 1 module(s), 3 proc(s) • 3/3 linked",
        )
        self.assertEqual(status_color(studio), config.C_XML_STRING)
        self.assertIn("1 module(s), 3 proc(s)", studio.btn_macros._hover_tooltip.resolve_text())

        studio._handle_vba_scan_error(VbaTrustAccessError("blocked"), show_errors=False)
        self.assertEqual(status_line(studio), "VBA COM Error: Trust Blocked")
        self.assertEqual(status_color(studio), config.C_DANGER)
        self.assertIn("VbaTrustAccessError", studio._message_detail)
        self.assertIn("COM Error: Trust Blocked", studio.btn_macros._hover_tooltip.resolve_text())

        # 4. Status line tooltip & floating LivePreviewDialog summary checks; cards clamp to the screen
        studio.set_message("Baseline Status", level="success", detail="Baseline detail text")
        studio.lbl_status.event_generate("<Enter>")
        studio.update()
        self.assertEqual(status_line(studio), "Baseline Status")
        self.assertEqual(status_color(studio), config.C_XML_STRING)
        self.assertEqual(studio._message_detail, "Baseline detail text")
        status_tip = studio.lbl_status._hover_tooltip
        status_tip.schedule(status_tip._source, delay_ms=0)
        studio.update_idletasks()
        self.assertIsNotNone(status_tip.tip_window)
        studio.lbl_status.event_generate("<Leave>")
        studio.update()
        self.assertIsNone(status_tip.tip_window)
        self.assertEqual(status_line(studio), "Baseline Status")

        # 5. Floating Live Preview summary reflects the live model structure; cards clamp to screen
        studio.open_live_preview()
        studio.update_idletasks()
        summary = studio.preview_pane.lbl_summary.cget("text")
        self.assertIn("1 custom tab(s)", summary)
        self.assertIn("3 control(s)", summary)
        studio.notebook.select(studio.tab_xml)

        # Tooltip cards near the screen corner are clamped back on screen
        studio.hover_tooltip.show(
            "Clamp check\nA tooltip opened at the bottom-right corner",
            studio.winfo_screenwidth() - 20,
            studio.winfo_screenheight() - 20,
        )
        studio.update_idletasks()
        self.assertIsNotNone(studio.hover_tooltip.tip_window)
        self.assertLess(
            studio.hover_tooltip.tip_window.winfo_rootx(), studio.winfo_screenwidth()
        )
        studio.hover_tooltip.hide()
        self.assertIsNone(studio.hover_tooltip.tip_window)


if __name__ == "__main__":
    unittest.main()
