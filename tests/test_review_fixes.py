"""Regression tests for code-review-advanced findings CR-001 .. CR-020."""

import os
import tempfile
import tkinter as tk
import unittest
import xml.etree.ElementTree as ET
import zipfile
from unittest import mock

from tests import answer_add_dialogs, load_starter_design
from ribbon_studio.constants import (
    CUSTOM_UI_07_PATH,
    CUSTOM_UI_14_PATH,
    OFFICE_2007_NS,
    OFFICE_2010_NS,
    OFFICE_IMAGE_REL_TYPE,
)
from ribbon_studio.core import (
    analyze_callback_links,
    clean_office_package,
    extract_ribbon_callbacks,
    generate_vba_code,
    inject_office_package,
    model_to_xml,
    parse_vba_procedures,
    read_office_package,
    validate_ribbon_xml,
    xml_to_model,
)
from ribbon_studio.core.vba_com import VbaModuleInfo, VbaProjectSnapshot
from ribbon_studio.models import RibbonNode
from ribbon_studio.ui import RibbonDesignerStudio
from ribbon_studio.ui.dialogs import CustomIconManagerDialog, DropdownItemsDialog
from ribbon_studio.ui.macro_manager import MacroManagerDialog

NS = f'xmlns="{OFFICE_2010_NS}"'
PNG = b"\x89PNG\r\n\x1a\nMOCK"
OFFICE_DOC_REL = (
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
    'relationships/officeDocument" Target="xl/workbook.xml"/>'
)


def _make_pkg(path: str, rels_extra: str = "", extra_parts: dict[str, bytes | str] | None = None) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/'
            'content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
        )
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/'
            f'2006/relationships">{OFFICE_DOC_REL}{rels_extra}</Relationships>',
        )
        zf.writestr("xl/workbook.xml", "<workbook/>")
        for name, data in (extra_parts or {}).items():
            zf.writestr(name, data)


class TestOfficePackageFixes(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = self._tmp.name

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_cr001_failed_replace_keeps_existing_destination_and_leaves_no_temp(self) -> None:
        src = os.path.join(self.tmp, "src.xlsm")
        dest = os.path.join(self.tmp, "dest.xlsm")
        _make_pkg(src)
        with open(dest, "wb") as fh:
            fh.write(b"PREVIOUS-DEST")
        with open(src, "rb") as fh:
            src_bytes = fh.read()

        with mock.patch(
            "ribbon_studio.core.office_package.os.replace", side_effect=OSError("locked")
        ):
            with self.assertRaises(OSError):
                inject_office_package(src, dest, f"<customUI {NS}/>")

        with open(dest, "rb") as fh:
            self.assertEqual(fh.read(), b"PREVIOUS-DEST")
        with open(src, "rb") as fh:
            self.assertEqual(fh.read(), src_bytes)
        self.assertEqual(sorted(os.listdir(self.tmp)), ["dest.xlsm", "src.xlsm"])

    def test_cr002_legacy_customui_rel_is_replaced_not_left_dangling(self) -> None:
        src = os.path.join(self.tmp, "legacy.xlsm")
        out = os.path.join(self.tmp, "out.xlsm")
        _make_pkg(
            src,
            rels_extra='<Relationship Id="rIdUI" Type="http://schemas.microsoft.com/office/2006/'
            'relationships/ui/extensibility" Target="/customUI/customUI.xml"/>',
            extra_parts={CUSTOM_UI_07_PATH: "<customUI/>"},
        )
        inject_office_package(src, out, f"<customUI {NS}><ribbon/></customUI>")
        with zipfile.ZipFile(out) as zf:
            rels = zf.read("_rels/.rels").decode()
            self.assertNotIn("customUI/customUI.xml", rels)
            self.assertEqual(rels.count("customUI/"), 1)
            self.assertIn(CUSTOM_UI_14_PATH, rels)
            self.assertNotIn(CUSTOM_UI_07_PATH, zf.namelist())

    def test_cr003_cr004_png_content_type_and_image_relationship_type(self) -> None:
        src = os.path.join(self.tmp, "src.xlsm")
        out = os.path.join(self.tmp, "out.xlsm")
        _make_pkg(src)
        inject_office_package(src, out, f"<customUI {NS}><ribbon/></customUI>", {"logo": PNG})
        with zipfile.ZipFile(out) as zf:
            types = zf.read("[Content_Types].xml").decode()
            self.assertEqual(types.count('Extension="png"'), 1)
            ET.fromstring(types)
            img_rels = zf.read("customUI/_rels/customUI14.xml.rels").decode()
            self.assertIn(OFFICE_IMAGE_REL_TYPE, img_rels)

        # Re-injecting must not add a second png Default
        out2 = os.path.join(self.tmp, "out2.xlsm")
        inject_office_package(out, out2, f"<customUI {NS}><ribbon/></customUI>", {"logo": PNG})
        with zipfile.ZipFile(out2) as zf:
            self.assertEqual(zf.read("[Content_Types].xml").decode().count('Extension="png"'), 1)

    def test_cr016_images_keyed_by_relationship_id(self) -> None:
        src = os.path.join(self.tmp, "src.xlsm")
        _make_pkg(
            src,
            extra_parts={
                CUSTOM_UI_14_PATH: f'<customUI {NS}><ribbon/></customUI>',
                "customUI/_rels/customUI14.xml.rels": (
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    f'<Relationship Id="rId3" Type="{OFFICE_IMAGE_REL_TYPE}" Target="images/logo.png"/>'
                    "</Relationships>"
                ),
                "customUI/images/logo.png": PNG,
                "customUI/images/orphan.png": PNG,
            },
        )
        pkg = read_office_package(src)
        self.assertEqual(set(pkg.custom_images), {"rId3", "orphan"})


class TestXmlEngineFixes(unittest.TestCase):
    def test_cr008_contextual_tabs_are_not_pulled_into_visual_tree(self) -> None:
        xml = (
            f'<customUI {NS}><ribbon><contextualTabs><tabSet idMso="TabSetChartTools">'
            '<tab id="ctab" label="X"><group id="g" label="G"/></tab></tabSet></contextualTabs>'
            "</ribbon></customUI>"
        )
        model, errors = xml_to_model(xml)
        self.assertEqual(model.children, [])
        self.assertTrue(errors)
        self.assertEqual(validate_ribbon_xml(model_to_xml(model)), [])

    def test_cr009_missing_label_is_not_invented_and_getlabel_wins(self) -> None:
        xml = (
            f'<customUI {NS}><ribbon><tabs><tab id="t" getLabel="GetL">'
            '<group id="g"><button id="b" label="B"/></group></tab></tabs></ribbon></customUI>'
        )
        model, _ = xml_to_model(xml)
        out = model_to_xml(model)
        root = ET.fromstring(out)
        tab = next(el for el in root.iter() if el.tag.endswith("}tab"))
        grp = next(el for el in root.iter() if el.tag.endswith("}group"))
        self.assertNotIn("label", tab.attrib)
        self.assertEqual(tab.attrib.get("getLabel"), "GetL")
        self.assertNotIn("label", grp.attrib)

        model.children[0].label = "Renamed"  # static label set while getLabel still present
        self.assertNotIn('label="Renamed"', model_to_xml(model))

    def test_cr010_office2007_preserved_blocks_are_moved_to_target_namespace(self) -> None:
        xml = (
            f'<customUI xmlns="{OFFICE_2007_NS}"><commands><command idMso="FileSave" onAction="S"/>'
            '</commands><ribbon><tabs><tab id="t" label="T"><group id="g" label="G"/></tab>'
            "</tabs></ribbon></customUI>"
        )
        model, _ = xml_to_model(xml)
        out = model_to_xml(model)
        self.assertNotIn(OFFICE_2007_NS, out)
        root = ET.fromstring(out)
        self.assertEqual(root[0].tag, f"{{{OFFICE_2010_NS}}}commands")

    def test_cr011_idq_tab_and_group_keep_idq_and_prefix_declaration(self) -> None:
        xml = (
            f'<customUI {NS} xmlns:x="urn:shared"><ribbon><tabs><tab idQ="x:Shared" label="S">'
            '<group idQ="x:Grp" label="G"/></tab></tabs></ribbon></customUI>'
        )
        model, _ = xml_to_model(xml)
        out = model_to_xml(model)
        self.assertIn('xmlns:x="urn:shared"', out)
        root = ET.fromstring(out)
        tab = next(el for el in root.iter() if el.tag.endswith("}tab"))
        grp = next(el for el in root.iter() if el.tag.endswith("}group"))
        self.assertEqual(tab.attrib, {"idQ": "x:Shared", "label": "S"})
        self.assertEqual(grp.attrib, {"idQ": "x:Grp", "label": "G"})


class TestVbaFixes(unittest.TestCase):
    def _model(self, controls: str) -> RibbonNode:
        model, errors = xml_to_model(
            f'<customUI {NS}><ribbon><tabs><tab id="t" label="T"><group id="g" label="G">'
            f"{controls}</group></tab></tabs></ribbon></customUI>"
        )
        self.assertEqual(errors, [])
        return model

    def test_cr005_shared_callback_generates_single_sub(self) -> None:
        model = self._model(
            '<button id="b1" label="A" onAction="OnClick"/><button id="b2" label="B" onAction="OnClick"/>'
            '<checkBox id="c1" label="C" onAction="OnClick"/>'
        )
        callbacks = extract_ribbon_callbacks(model)
        self.assertEqual(len(callbacks), 1)
        self.assertEqual(callbacks[0], ("OnClick", "A, B, C", "button"))
        code = generate_vba_code(model)
        self.assertEqual(code.count("Sub OnClick("), 1)
        self.assertIn("[Warning]: 'OnClick' is shared", code)
        self.assertEqual(len(parse_vba_procedures(code, "Gen")), 1)

    def test_cr012_gallery_uses_selection_signature(self) -> None:
        model = self._model('<gallery id="gal" label="Gal" onAction="PickGal"><item id="i1" label="1"/></gallery>')
        self.assertIn(
            "Sub PickGal(control As IRibbonControl, id As String, index As Integer)",
            generate_vba_code(model),
        )
        one_param = "Public Sub PickGal(control As IRibbonControl)\nEnd Sub"
        snap = VbaProjectSnapshot(
            "x.xlsm", "excel", [VbaModuleInfo("Module1", 1, one_param, parse_vba_procedures(one_param, "Module1"))]
        )
        report = analyze_callback_links(extract_ribbon_callbacks(model), snap)
        self.assertEqual((report.ready, report.incompatible), (0, ("PickGal",)))

    def test_cr018_cr019_quotes_escaped_and_invalid_macros_reported(self) -> None:
        model = self._model(
            '<button id="b1" label="Say &quot;Hi&quot;" onAction="SayHi"/>'
            '<button id="b2" label="Bad" onAction="Run Report"/>'
        )
        code = generate_vba_code(model)
        self.assertIn("('Say \"\"Hi\"\"')", code)
        self.assertIn("Skipped invalid macro name 'Run Report'", code)


class TestStudioUiFixes(unittest.TestCase):
    def setUp(self) -> None:
        self.studio = RibbonDesignerStudio()
        self.studio.withdraw()
        self.studio.update_idletasks()
        load_starter_design(self.studio)

    def tearDown(self) -> None:
        if self.studio.winfo_exists():
            self.studio.destroy()

    def test_cr006_declining_overwrite_keeps_manual_xml(self) -> None:
        studio = self.studio
        manual = f'<customUI {NS}><ribbon><tabs><tab id="manual" label="Manual"/></tabs></ribbon></customUI>'
        studio.xml_pane.set_text(manual)
        studio.selected_node = studio.ribbon_model.children[0]
        with mock.patch("ribbon_studio.ui.main_window.prompt_text_dialog", return_value="Renamed"), mock.patch(
            "ribbon_studio.ui.main_window.messagebox.askyesno", return_value=False
        ) as ask:
            studio.on_ctx_rename()
        ask.assert_called_once()
        self.assertEqual(studio.xml_pane.get_text().strip(), manual)
        self.assertEqual(studio.ribbon_model.children[0].label, "Renamed")

    def test_cr007_file_without_tabs_replaces_previous_tree(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "qat_only.xlsm")
            _make_pkg(
                src,
                extra_parts={
                    CUSTOM_UI_14_PATH: f'<customUI {NS}><commands><command idMso="FileSave" onAction="S"/>'
                    "</commands></customUI>"
                },
            )
            with mock.patch("ribbon_studio.ui.main_window.messagebox.showinfo"):
                self.studio.load_office_file(src)
        self.assertEqual(self.studio.ribbon_model.children, [])
        self.assertEqual(self.studio.ribbon_model.active_preserved_tags(), ["<commands>"])
        self.assertIn("FileSave", self.studio.xml_pane.get_text())

    def test_cr013_dropdown_item_ids_unique_across_dropdowns(self) -> None:
        studio = self.studio
        grp = studio.ribbon_model.children[0].children[0]
        dd2 = RibbonNode("dropDown", "dd_Second", "Second")
        grp.add_child(dd2)
        first_dd = next(c for c in grp.children if c.node_type == "dropDown")
        for dd in (first_dd, dd2, dd2):
            dlg = DropdownItemsDialog(studio, dd)
            with mock.patch("ribbon_studio.ui.dialogs.prompt_text_dialog", return_value="Yes"):
                dlg.on_add_item()
            dlg.destroy()
        studio.sync_model_to_code()
        self.assertFalse(
            [m for m in validate_ribbon_xml(studio.xml_pane.get_text()) if "[Duplicate ID]" in m]
        )
        self.assertEqual([c.node_id for c in dd2.children], ["it_dd_Second_Yes", "it_dd_Second_Yes_2"])

    def test_cr014_dialog_cannot_close_while_vba_update_is_saving(self) -> None:
        dlg = MacroManagerDialog(self.studio)
        dlg._writing_vba = True
        dlg._request_close()
        self.assertTrue(dlg.winfo_exists())
        dlg._writing_vba = False
        dlg._request_close()
        self.assertFalse(dlg.winfo_exists())

    def test_cr017_add_control_targets_group_of_nested_selection(self) -> None:
        studio = self.studio
        tab2 = RibbonNode("tab", "tab2", "Tab 2")
        grp2 = RibbonNode("group", "grp2", "Group 2")
        dd = RibbonNode("dropDown", "dd2", "DD")
        item = RibbonNode("item", "it2", "Item")
        studio.ribbon_model.add_child(tab2)
        tab2.add_child(grp2)
        grp2.add_child(dd)
        dd.add_child(item)
        studio.selected_node = item
        with answer_add_dialogs("Run"):
            studio.on_add_button()
        self.assertEqual(grp2.children[-1].node_type, "button")

    def test_cr015_cr019_inject_warns_on_missing_icon_and_invalid_macro(self) -> None:
        studio = self.studio
        btn = next(n for n in studio._node_map.values() if n.node_type == "button")
        studio.selected_node = btn
        btn.attributes["image"] = "ghostIcon"
        studio.assign_macro(studio.selected_node, "Run Report")
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "src.xlsm")
            out = os.path.join(tmp, "out.xlsm")
            _make_pkg(src)
            self.assertTrue(studio._attach_document(src))
            with mock.patch(
                "ribbon_studio.ui.main_window.messagebox.askyesno", return_value=False
            ) as ask, mock.patch("ribbon_studio.ui.main_window.filedialog.asksaveasfilename") as save:
                self.assertFalse(studio.on_save())
            ask.assert_called_once()
            warning_text = ask.call_args[0][1]
            self.assertIn("ghostIcon", warning_text)
            self.assertIn("[Invalid Macro]", warning_text)
            save.assert_not_called()
            self.assertFalse(os.path.exists(out))

    def test_cr020_non_png_icon_is_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            jpg = os.path.join(tmp, "photo.jpg")
            with open(jpg, "wb") as fh:
                fh.write(b"\xff\xd8\xff\xe0JPEGDATA")
            mgr = CustomIconManagerDialog(self.studio)
            with mock.patch("ribbon_studio.ui.dialogs.filedialog.askopenfilename", return_value=jpg), mock.patch(
                "ribbon_studio.ui.dialogs.prompt_text_dialog", return_value="photo"
            ), mock.patch("ribbon_studio.ui.dialogs.messagebox.showerror") as err:
                mgr.on_add_png()
            err.assert_called_once()
            self.assertNotIn("photo", self.studio.custom_icons)
            mgr.destroy()


if __name__ == "__main__":
    unittest.main()
