import os
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

from easy_ribbon_designer.constants import (
    CUSTOM_UI_07_PATH,
    CUSTOM_UI_14_PATH,
    OFFICE_2007_EXTENSIBILITY_REL_TYPE,
    OFFICE_2007_NS,
    OFFICE_2010_NS,
    STARTER_TEMPLATES,
)
from easy_ribbon_designer import core as designer_core
from easy_ribbon_designer.core import (
    clean_office_package,
    detect_office_host,
    extract_dynamic_callbacks,
    extract_ribbon_callbacks,
    format_xml_string,
    generate_dynamic_callback_stub,
    generate_vba_code,
    inject_office_package,
    inspect_office_package_host,
    model_to_xml,
    read_office_package,
    strip_xml_namespace,
    validate_ribbon_model,
    validate_ribbon_xml,
    xml_to_model,
)
from easy_ribbon_designer.models import RibbonNode
from tests import create_default_ribbon_model


class TestXmlEngineAndValidator(unittest.TestCase):
    def test_strip_namespace_and_format_xml(self) -> None:
        self.assertEqual(strip_xml_namespace(f"{{{OFFICE_2010_NS}}}customUI"), "customUI")
        self.assertEqual(strip_xml_namespace("button"), "button")

        formatted = format_xml_string('<customUI><ribbon><tabs/></ribbon></customUI>')
        self.assertIn("    <ribbon>", formatted)
        self.assertNotIn("\n\n", formatted)

        with self.assertRaises(Exception):
            format_xml_string("<broken>")

    def test_lossless_roundtrip_and_schema_ordering(self) -> None:
        complex_xml = f"""
        <customUI xmlns="{OFFICE_2010_NS}" onLoad="OnRibbonLoad">
            <commands>
                <command idMso="FileSave" onAction="InterceptSave"/>
            </commands>
            <ribbon startFromScratch="false">
                <qat>
                    <sharedControls>
                        <button idMso="FileSave"/>
                    </sharedControls>
                </qat>
                <tabs>
                    <tab id="tabMain" label="Main">
                        <group id="grpOps" label="Ops">
                            <button id="btnRun" label="Run" image="logoPng" size="large" onAction="modMain.RunAction"/>
                            <separator id="sepA"/>
                            <menu id="mnuMore" label="More" size="normal">
                                <button id="btnSub" label="Sub" onAction="SubAction"/>
                                <menuSeparator id="msep1"/>
                            </menu>
                            <dropDown id="ddOpts" label="Options" onAction="OnSelectOpt">
                                <item id="it1" label="One"/>
                            </dropDown>
                            <checkBox id="chkFlag" label="Flag" onAction="OnToggleFlag"/>
                            <editBox id="ebFilter" label="Filter" onChange="OnFilterChange"/>
                        </group>
                    </tab>
                    <tab idMso="TabHome">
                        <group id="grpBuilt" label="Home Extra"/>
                    </tab>
                </tabs>
                <contextualTabs>
                    <tabSet idMso="TabSetTableToolsExcel"/>
                </contextualTabs>
            </ribbon>
            <backstage>
                <button id="bsBtn" label="Custom" onAction="OnBackstage"/>
            </backstage>
        </customUI>
        """
        model, errors = xml_to_model(complex_xml)
        self.assertEqual(errors, [])
        self.assertEqual(
            model.active_preserved_tags(),
            ["<commands>", "<qat>", "<contextualTabs>", "<backstage>"],
        )
        self.assertEqual(model.attributes.get("onLoad"), "OnRibbonLoad")

        regenerated = model_to_xml(model)
        root_el = ET.fromstring(regenerated)
        root_children = [strip_xml_namespace(ch.tag) for ch in root_el]
        self.assertEqual(root_children, ["commands", "ribbon", "backstage"])

        ribbon_el = root_el[1]
        self.assertEqual(ribbon_el.attrib.get("startFromScratch"), "false")
        ribbon_children = [strip_xml_namespace(ch.tag) for ch in ribbon_el]
        self.assertEqual(ribbon_children, ["qat", "tabs", "contextualTabs"])

        # Re-parse regenerated XML and check key preserved elements/attributes
        model2, errors2 = xml_to_model(regenerated)
        self.assertEqual(errors2, [])
        self.assertEqual(len(model2.children), 2)
        btn = model2.children[0].children[0].children[0]
        self.assertEqual(btn.attributes.get("image"), "logoPng")
        self.assertEqual(btn.attributes.get("onAction"), "modMain.RunAction")
        sep = model2.children[0].children[0].children[1]
        self.assertNotIn("label", sep.attributes)

    def test_validator_catches_all_error_categories(self) -> None:
        self.assertEqual(validate_ribbon_xml(model_to_xml(create_default_ribbon_model())), [])

        self.assertTrue(validate_ribbon_xml("   "))
        syntax = validate_ribbon_xml("<customUI><tab></customUI>")
        self.assertTrue(any("[Syntax Error]" in msg for msg in syntax))

        wrong_root = validate_ribbon_xml('<ribbon xmlns="x"><tabs/></ribbon>')
        self.assertTrue(any("[Structure]" in msg for msg in wrong_root))

        dup_id_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon><tabs>'
            '<tab id="dup"><group id="g"><button id="dup" onAction="123BadName!"/></group></tab>'
            "</tabs></ribbon></customUI>"
        )
        issues = validate_ribbon_xml(dup_id_xml)
        self.assertTrue(any("[Duplicate ID]" in msg for msg in issues))
        self.assertTrue(any("[Invalid Macro]" in msg for msg in issues))

        # Dotted module macro names must be accepted by validator
        dotted_valid = (
            f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon><tabs>'
            '<tab id="t1"><group id="g1"><button id="b1" onAction="modMain.RunTask"/></group></tab>'
            "</tabs></ribbon></customUI>"
        )
        self.assertEqual(validate_ribbon_xml(dotted_valid), [])

        no_tabs = f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon/></customUI>'
        self.assertTrue(any("[Warning]" in msg for msg in validate_ribbon_xml(no_tabs)))

    def test_validate_ribbon_model_catches_duplicates_invalid_macro_schema_and_missing_icon(self) -> None:
        root = RibbonNode("root", "customUI")
        tab = RibbonNode("tab", "dup_id", "Tools")
        grp = RibbonNode("group", "grp_1", "Main")
        btn = RibbonNode("button", "dup_id", "Run")
        btn.attributes["onAction"] = "123 bad!"
        btn.attributes["image"] = "missing_logo"
        mnu = RibbonNode("menu", "mnu_1", "More")
        mnu.attributes["onAction"] = "ShouldNotExist"
        grp.add_child(btn)
        grp.add_child(mnu)
        tab.add_child(grp)
        root.add_child(tab)

        issues = validate_ribbon_model(root, custom_icons={})
        self.assertTrue(any("[Duplicate ID]" in msg for msg in issues), issues)
        self.assertTrue(any("[Invalid Macro]" in msg for msg in issues), issues)
        self.assertTrue(any("[Schema]" in msg for msg in issues), issues)
        self.assertTrue(any("[Missing Icon]" in msg for msg in issues), issues)

    def test_validate_ribbon_model_passes_valid_tree(self) -> None:
        model = create_default_ribbon_model()
        btn = model.children[0].children[0].children[0]
        btn.attributes["image"] = "ok_logo"
        issues = validate_ribbon_model(model, custom_icons={"ok_logo": b"png"})
        self.assertEqual(issues, [])

    def test_find_validation_error_lines_removed(self) -> None:
        self.assertFalse(hasattr(designer_core, "find_validation_error_lines"))
        self.assertFalse(hasattr(designer_core, "atomic_copy_file"))
        self.assertFalse(hasattr(designer_core, "CallbackBinding"))

    def test_empty_tabs_omitted_and_non_tab_xml_roundtrips(self) -> None:
        # startFromScratch-only ribbon must not emit schema-invalid <tabs/>
        sfs_xml = f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon startFromScratch="true"/></customUI>'
        model, errors = xml_to_model(sfs_xml)
        self.assertEqual(errors, [])
        out_xml = model_to_xml(model)
        self.assertNotIn("<tabs", out_xml)
        self.assertEqual(validate_ribbon_xml(out_xml), [])

        # Commands-only XML also parses cleanly
        cmd_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}">'
            '<commands><command idMso="FileSave" onAction="MySave"/></commands>'
            "</customUI>"
        )
        m_cmd, e_cmd = xml_to_model(cmd_xml)
        self.assertEqual(e_cmd, [])
        self.assertEqual(m_cmd.active_preserved_tags(), ["<commands>"])

        # Explicit empty <tabs/> must be caught as a [Schema] error
        bad_empty_tabs = f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon><tabs/></ribbon></customUI>'
        issues = validate_ribbon_xml(bad_empty_tabs)
        self.assertTrue(any("[Schema]" in msg and "<tabs/>" in msg for msg in issues), issues)

    def test_xml_engine_rejects_wrong_root_preserves_docs_and_comments_and_omits_idmso_label(self) -> None:
        _m, errs = xml_to_model("<workbook><tab id='t1'/></workbook>")
        self.assertTrue(errs and "customUI" in errs[0], errs)

        doc_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}">'
            "<ribbon><tabs>"
            '<!-- tab note -->'
            '<tab id="t1" label="Tab"><documentation>Tab doc</documentation>'
            '<group id="g1" label="Grp"><documentation>Grp doc</documentation>'
            '<button idMso="FileSave"/>'
            "</group></tab></tabs></ribbon></customUI>"
        )
        model, errors = xml_to_model(doc_xml)
        self.assertEqual(errors, [])
        # Even if UI sets a display label on an idMso node, XML must not emit label=
        model.children[0].children[0].children[0].label = "Save Display"
        out1 = model_to_xml(model)
        out2 = format_xml_string(out1)
        self.assertIn("<documentation>Tab doc</documentation>", out1)
        self.assertIn("<documentation>Grp doc</documentation>", out1)
        self.assertNotIn('label="Save Display"', out1)
        self.assertEqual(out1, out2)

    def test_validator_checks_onload_dynamic_callbacks_invalid_ids_launcher_and_preserved_collisions(self) -> None:
        root = RibbonNode("root", "customUI")
        root.attributes["onLoad"] = "mod."
        root.preserved_blocks["backstage"] = '<backstage><button id="sharedId" label="BS"/></backstage>'
        tab = RibbonNode("tab", "t1", "Tab")
        grp = RibbonNode("group", "g1", "Grp")
        launcher = RibbonNode("dialogBoxLauncher", "launcher_1")
        launcher.add_child(RibbonNode("button", "btnLaunch", ""))
        btn = RibbonNode("button", "sharedId", "Btn")
        btn.attributes["getEnabled"] = "bad..name"
        grp.add_child(launcher)
        grp.add_child(btn)  # Invalid: button after dialogBoxLauncher
        tab.add_child(grp)
        root.add_child(tab)

        issues = validate_ribbon_model(root)
        self.assertTrue(any("onLoad" in m for m in issues), issues)
        self.assertTrue(any("getEnabled" in m for m in issues), issues)
        self.assertTrue(any("dialogBoxLauncher" in m for m in issues), issues)
        self.assertTrue(any("[Duplicate ID]" in m and "sharedId" in m for m in issues), issues)

        bad_id_xml = (
            f'<customUI xmlns="{OFFICE_2010_NS}" onLoad="bad.">'
            '<ribbon><tabs><tab id="123bad"><group id="g1">'
            '<dynamicMenu id="d1" label="Dyn" getContent="bad..dyn"/>'
            "</group></tab></tabs></ribbon></customUI>"
        )
        xml_issues = validate_ribbon_xml(bad_id_xml)
        self.assertTrue(any("[Invalid ID]" in m for m in xml_issues), xml_issues)
        self.assertTrue(any("onLoad" in m for m in xml_issues), xml_issues)
        self.assertTrue(any("getContent" in m for m in xml_issues), xml_issues)

    def test_utf8_bom_and_xml_launcher_validation_and_clone_isolation(self) -> None:
        bom_xml = (
            "\ufeff"
            f'<customUI xmlns="{OFFICE_2010_NS}" xmlns:x="urn:shared">'
            '<ribbon><tabs><tab idQ="x:SharedTab" label="Shared">'
            '<group id="g1" label="G">'
            '<dialogBoxLauncher><button id="bLaunch"/></dialogBoxLauncher>'
            '<button id="bAfter" label="After"/>'
            "</group></tab></tabs></ribbon></customUI>"
        )
        # BOM-prefixed XML parses, formats, and validates cleanly (catching misplaced launcher)
        model, errors = xml_to_model(bom_xml)
        self.assertEqual(errors, [])
        self.assertIn('xmlns:x="urn:shared"', model_to_xml(model))
        self.assertIn("<customUI", format_xml_string(bom_xml))
        issues = validate_ribbon_xml(bom_xml)
        self.assertTrue(any("dialogBoxLauncher" in m for m in issues), issues)

        # Clone must isolate nested list/dict attributes & preserved_blocks from original
        btn = model.children[0].children[0].children[1]
        btn.attributes["_leading_comments"] = ["note"]
        cloned = model.clone()
        cloned.preserved_blocks["ribbon_attribs"]["startFromScratch"] = "true"
        cloned.children[0].children[0].children[1].attributes["_leading_comments"].append("mutated")
        self.assertNotIn("startFromScratch", model.preserved_blocks["ribbon_attribs"])
        self.assertEqual(btn.attributes["_leading_comments"], ["note"])


class TestVbaGeneratorConnection(unittest.TestCase):
    def test_extract_and_generate_vba_including_module_qualified_macros(self) -> None:
        model = RibbonNode("root", "customUI")
        tab = RibbonNode("tab", "t1", "Tab 1")
        grp = RibbonNode("group", "g1", "Group 1")
        model.add_child(tab)
        tab.add_child(grp)

        b1 = RibbonNode("button", "b1", "Export")
        b1.attributes["onAction"] = "modRibbon.OnExport"
        chk = RibbonNode("checkBox", "chk1", "Enabled")
        chk.attributes["onAction"] = "OnToggle"
        dd = RibbonNode("dropDown", "dd1", "Region")
        dd.attributes["onAction"] = "OnPickRegion"
        eb = RibbonNode("editBox", "eb1", "Search")
        eb.attributes["onChange"] = "OnSearchText"

        for ctrl in (b1, chk, dd, eb):
            grp.add_child(ctrl)

        callbacks = extract_ribbon_callbacks(model)
        self.assertEqual(len(callbacks), 4)

        code = generate_vba_code(model)
        # Dotted module macro must emit module hint + valid Sub signature without dot in Sub name
        self.assertIn("Place in module: [modRibbon]", code)
        self.assertIn("Sub OnExport(control As IRibbonControl)", code)
        self.assertNotIn("Sub modRibbon.OnExport", code)
        self.assertIn("Sub OnToggle(control As IRibbonControl, pressed As Boolean)", code)
        self.assertIn(
            "Sub OnPickRegion(control As IRibbonControl, id As String, index As Integer)", code
        )
        self.assertIn("Sub OnSearchText(control As IRibbonControl, text As String)", code)

    def test_empty_callbacks_notice(self) -> None:
        empty_model = RibbonNode("root", "customUI")
        code = generate_vba_code(empty_model)
        self.assertIn("No control has a Macro Callback assigned yet", code)

    def test_combobox_dynamic_menu_and_dynamic_deduplication(self) -> None:
        model, errors = xml_to_model(STARTER_TEMPLATES["advanced_all"][1])
        self.assertEqual(errors, [])
        code = generate_vba_code(model)
        self.assertIn("Sub OnChangeAdvTarget(control As IRibbonControl, text As String)", code)
        self.assertIn("Sub OnGetDynamicContent(control As IRibbonControl, ByRef returnedVal)", code)
        self.assertIn("http://schemas.microsoft.com/office/2009/07/customui", code)

        # Shared dynamic callback across two attributes emits only one Sub, with module hint
        root = RibbonNode("root", "customUI")
        tab = RibbonNode("tab", "t1", "T")
        grp = RibbonNode("group", "g1", "G")
        b1 = RibbonNode("button", "b1", "One")
        b1.attributes["getEnabled"] = "modDyn.CheckFlag"
        b2 = RibbonNode("button", "b2", "Two")
        b2.attributes["getVisible"] = "modDyn.checkflag"
        grp.add_child(b1)
        grp.add_child(b2)
        tab.add_child(grp)
        root.add_child(tab)
        dyn = extract_dynamic_callbacks(root)
        self.assertEqual(len(dyn), 1)
        stub = generate_dynamic_callback_stub("getEnabled", "modDyn.CheckFlag", "One")
        self.assertIn("Place in module: [modDyn]", stub)
        self.assertIn("Sub CheckFlag(control As IRibbonControl, ByRef returnedVal)", stub)

        # Action callbacks must also deduplicate case-insensitively (VBA rules)
        b1.attributes["onAction"] = "OnRunJob"
        b2.attributes["onAction"] = "onrunjob"
        cbs = extract_ribbon_callbacks(root)
        self.assertEqual(len(cbs), 1)
        self.assertEqual(cbs[0][0], "OnRunJob")
        self.assertEqual(generate_vba_code(root).count("Sub OnRunJob("), 1)


class TestOfficePackageIO(unittest.TestCase):
    def _create_dummy_office_zip(
        self, path: str, rels_xml: str | None = None, custom_xml_07: str | None = None
    ) -> None:
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", "<Types/>")
            zf.writestr("xl/workbook.xml", "<workbook/>")
            if rels_xml is not None:
                zf.writestr("_rels/.rels", rels_xml)
            if custom_xml_07 is not None:
                zf.writestr(CUSTOM_UI_07_PATH, custom_xml_07)

    def test_inject_read_and_clean_roundtrip(self) -> None:
        xml_payload = model_to_xml(create_default_ribbon_model())
        png_bytes = b"\x89PNG\r\n\x1a\nMOCKPNGDATA"

        with tempfile.TemporaryDirectory() as tmp:
            src_xlsm = os.path.join(tmp, "source.xlsm")
            out_xlsm = os.path.join(tmp, "injected.xlsm")
            clean_xlsm = os.path.join(tmp, "cleaned.xlsm")

            self._create_dummy_office_zip(
                src_xlsm,
                rels_xml=(
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                    "</Relationships>"
                ),
            )

            pkg_before = read_office_package(src_xlsm)
            self.assertIsNone(pkg_before.xml_path)
            self.assertEqual(pkg_before.custom_images, {})

            # Inject XML + custom icon
            inject_office_package(src_xlsm, out_xlsm, xml_payload, {"brandLogo": png_bytes})
            pkg_after = read_office_package(out_xlsm)
            self.assertEqual(pkg_after.xml_path, CUSTOM_UI_14_PATH)
            self.assertIn("customTab_1", pkg_after.xml_content)
            self.assertEqual(pkg_after.custom_images, {"brandLogo": png_bytes})

            with zipfile.ZipFile(out_xlsm, "r") as zf:
                names = set(zf.namelist())
                self.assertIn("customUI/_rels/customUI14.xml.rels", names)
                self.assertIn("customUI/images/brandLogo.png", names)
                rels = zf.read("_rels/.rels").decode("utf-8")
                self.assertIn(CUSTOM_UI_14_PATH, rels)
                # Preserve non-UI parts untouched
                self.assertIn("xl/workbook.xml", names)

            # Clean package removes all customUI entries and root rels link
            clean_office_package(out_xlsm, clean_xlsm)
            pkg_clean = read_office_package(clean_xlsm)
            self.assertIsNone(pkg_clean.xml_path)
            self.assertEqual(pkg_clean.custom_images, {})
            with zipfile.ZipFile(clean_xlsm, "r") as zf:
                self.assertFalse(any(n.startswith("customUI/") for n in zf.namelist()))
                self.assertNotIn("customUI/", zf.read("_rels/.rels").decode("utf-8"))

    def test_inject_without_rels_and_customui07_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            doc07 = os.path.join(tmp, "legacy.xlsm")
            self._create_dummy_office_zip(
                doc07, rels_xml=None, custom_xml_07="<customUI><ribbon/></customUI>"
            )

            pkg07 = read_office_package(doc07)
            self.assertEqual(pkg07.xml_path, CUSTOM_UI_07_PATH)

            # Writing onto the original source is refused; the source stays byte-identical
            with open(doc07, "rb") as fh:
                original_bytes = fh.read()
            with self.assertRaises(ValueError):
                inject_office_package(doc07, doc07, model_to_xml(create_default_ribbon_model()), None)
            with self.assertRaises(ValueError):
                clean_office_package(doc07, doc07)
            with open(doc07, "rb") as fh:
                self.assertEqual(fh.read(), original_bytes)

            # Inject into a new file adds _rels/.rels if missing
            out07 = os.path.join(tmp, "legacy_CustomUI.xlsm")
            inject_office_package(doc07, out07, model_to_xml(create_default_ribbon_model()), None)
            with zipfile.ZipFile(out07, "r") as zf:
                self.assertIn("_rels/.rels", zf.namelist())
                self.assertIn(CUSTOM_UI_14_PATH, zf.namelist())

            with self.assertRaises(ValueError):
                inject_office_package(doc07, out07, "   ")

    def test_structure_detection_identifies_word_excel_powerpoint_even_if_misnamed(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            # 1. Word package disguised with .xlsx extension
            word_as_xlsx = os.path.join(tmp, "misnamed_word.xlsx")
            with zipfile.ZipFile(word_as_xlsx, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr(
                    "[Content_Types].xml",
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                    '<Override PartName="/word/document.xml" '
                    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                    "</Types>",
                )
                zf.writestr("word/document.xml", "<document/>")

            # 2. PowerPoint macro-enabled package disguised with .docm extension
            ppt_as_docm = os.path.join(tmp, "misnamed_ppt.docm")
            with zipfile.ZipFile(ppt_as_docm, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr(
                    "[Content_Types].xml",
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                    '<Override PartName="/ppt/presentation.xml" '
                    'ContentType="application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"/>'
                    "</Types>",
                )
                zf.writestr("ppt/presentation.xml", "<presentation/>")
                zf.writestr("ppt/vbaProject.bin", b"VBA")

            # 3. Excel macro-enabled package disguised with .pptx extension
            excel_as_pptx = os.path.join(tmp, "misnamed_excel.pptx")
            with zipfile.ZipFile(excel_as_pptx, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr(
                    "_rels/.rels",
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" '
                    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
                    'Target="/xl/workbook.xml"/></Relationships>',
                )
                zf.writestr("xl/workbook.xml", "<workbook/>")

            self.assertEqual(detect_office_host(word_as_xlsx), "word")
            self.assertEqual(inspect_office_package_host(word_as_xlsx), ("word", False))
            self.assertEqual(read_office_package(word_as_xlsx).host_app, "word")

            self.assertEqual(detect_office_host(ppt_as_docm), "powerpoint")
            self.assertEqual(inspect_office_package_host(ppt_as_docm), ("powerpoint", True))
            self.assertEqual(read_office_package(ppt_as_docm).host_app, "powerpoint")

            self.assertEqual(detect_office_host(excel_as_pptx), "excel")
            self.assertEqual(read_office_package(excel_as_pptx).host_app, "excel")

    def test_office_2007_rel_type_prefixed_rels_and_image_format_preservation(self) -> None:
        xml_2007 = (
            f'<customUI xmlns="{OFFICE_2007_NS}">'
            '<ribbon><tabs><tab id="t1" label="Old">'
            '<group id="g1" label="Grp"><button id="b1" label="Go" image="jpgIcon"/></group>'
            "</tab></tabs></ribbon></customUI>"
        )
        jpg_bytes = b"\xff\xd8\xff\xe0MOCKJPEGDATA"
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "prefixed.xlsm")
            out = os.path.join(tmp, "out2007.xlsm")
            with zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
                zf.writestr("xl/workbook.xml", "<workbook/>")
                zf.writestr(
                    "_rels/.rels",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<r:Relationships xmlns:r="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<r:Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                    '<r:Relationship Id="rIdOld" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="/CustomUI/customUI14.xml"/>'
                    "</r:Relationships>",
                )
                zf.writestr("CustomUI/customUI14.xml", "<customUI/>")

            # Invalid icon ID must be rejected
            with self.assertRaises(ValueError):
                inject_office_package(src, out, xml_2007, {"../evil": jpg_bytes})

            inject_office_package(src, out, xml_2007, {"jpgIcon": jpg_bytes})
            with zipfile.ZipFile(out, "r") as zf:
                names = set(zf.namelist())
                self.assertIn(CUSTOM_UI_07_PATH, names)
                self.assertNotIn("CustomUI/customUI14.xml", names)
                self.assertIn("customUI/images/jpgIcon.jpg", names)

                rels_root = ET.fromstring(zf.read("_rels/.rels"))
                rels_by_target = {r.attrib.get("Target"): r.attrib.get("Type") for r in rels_root}
                self.assertIn("xl/workbook.xml", rels_by_target)
                self.assertEqual(rels_by_target.get(CUSTOM_UI_07_PATH), OFFICE_2007_EXTENSIBILITY_REL_TYPE)

                ct_text = zf.read("[Content_Types].xml").decode("utf-8")
                self.assertIn('Extension="jpg"', ct_text)
                self.assertIn('ContentType="image/jpeg"', ct_text)

            pkg = read_office_package(out)
            self.assertEqual(pkg.xml_path, CUSTOM_UI_07_PATH)
            self.assertEqual(pkg.custom_images.get("jpgIcon"), jpg_bytes)

    def test_read_office_package_handles_utf8_bom_customui(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            bom_xlsm = os.path.join(tmp, "bom.xlsm")
            xml_bytes = (
                b"\xef\xbb\xbf"
                + f'<customUI xmlns="{OFFICE_2010_NS}"><ribbon><tabs><tab id="t1" label="T"/></tabs></ribbon></customUI>'.encode(
                    "utf-8"
                )
            )
            with zipfile.ZipFile(bom_xlsm, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("[Content_Types].xml", "<Types/>")
                zf.writestr("xl/workbook.xml", "<workbook/>")
                zf.writestr(CUSTOM_UI_14_PATH, xml_bytes)

            pkg = read_office_package(bom_xlsm)
            self.assertFalse(pkg.xml_content.startswith("\ufeff"))
            model, errors = xml_to_model(pkg.xml_content)
            self.assertEqual(errors, [])
            self.assertEqual(len(model.children), 1)


if __name__ == "__main__":
    unittest.main()
