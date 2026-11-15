"""Live Preview layout engine: customUI XML -> Ribbon laid out with Office's RibbonX rules."""

import unittest

from tests import ROUNDTRIP_XML
from ribbon_studio.core import build_ribbon_preview, layout_group_controls

NS = 'xmlns="http://schemas.microsoft.com/office/2009/07/customui"'


def _ribbon(tabs_xml: str, ribbon_attrs: str = "", extra: str = "", host: str = "excel"):
    return build_ribbon_preview(
        f"<customUI {NS}>{extra}<ribbon {ribbon_attrs}><tabs>{tabs_xml}</tabs></ribbon></customUI>",
        host=host,
    )


def _group(xml_controls: str):
    rib = _ribbon(f'<tab id="t" label="T"><group id="g" label="G">{xml_controls}</group></tab>')
    tab = next(t for t in rib.tabs if t.key == "t")
    return tab.groups[0]


def _shape(group):
    return [(c.kind, [[i.key for i in r.items] for r in c.rows]) for c in group.columns]


class TestColumnLayout(unittest.TestCase):
    def test_normal_controls_stack_three_per_column_and_large_breaks(self) -> None:
        g = _group(
            '<button id="a" label="A"/><button id="b" label="B"/><button id="c" label="C"/>'
            '<button id="d" label="D"/><button id="L" label="Large" size="large"/>'
            '<button id="e" label="E"/>'
        )
        self.assertEqual(
            _shape(g),
            [
                ("stack", [["a"], ["b"], ["c"]]),
                ("stack", [["d"]]),
                ("large", [["L"]]),
                ("stack", [["e"]]),
            ],
        )

    def test_separator_box_and_button_group(self) -> None:
        g = _group(
            '<button id="a"/><separator id="s"/>'
            '<box id="h"><button id="h1"/><button id="h2"/></box>'
            '<buttonGroup id="bg"><button id="x" label="X" imageMso="Copy"/>'
            '<button id="y" label="Y" showLabel="true"/></buttonGroup>'
            '<box id="v" boxStyle="vertical"><button id="v1"/><checkBox id="v2"/></box>'
        )
        self.assertEqual(
            _shape(g),
            [
                ("stack", [["a"]]),
                ("separator", []),
                ("stack", [["h1", "h2"], ["x", "y"]]),
                ("vbox", [["v1"], ["v2"]]),
            ],
        )
        bg_row = g.columns[2].rows[1]
        self.assertEqual(bg_row.kind, "buttonGroup")
        # Controls in a buttonGroup show the image only, unless showLabel="true"
        self.assertEqual([c.show_label for c in bg_row.items], [False, True])

    def test_size_only_applies_to_large_capable_controls(self) -> None:
        g = _group('<checkBox id="c" size="large"/><menu id="m" size="large"/>')
        self.assertEqual(_shape(g), [("stack", [["c"]]), ("large", [["m"]])])
        self.assertEqual(layout_group_controls([]), [])

    def test_control_attributes(self) -> None:
        g = _group(
            '<button id="hid" visible="false"/>'
            '<button id="dis" label="D" enabled="false" image="logo"/>'
            '<button idMso="Copy"/>'
            '<button id="dyn" getLabel="GetCaption" getImage="GetImg"/>'
            '<button id="noimg" label="N" showImage="false" imageMso="Filter"/>'
            '<splitButton id="sp" size="large"><button id="spb" label="Export" imageMso="FileSave"/>'
            '<menu id="spm"/></splitButton>'
            '<dialogBoxLauncher><button id="dl" onAction="Opts"/></dialogBoxLauncher>'
        )
        ctrls = {i.key: i for c in g.columns for r in c.rows for i in r.items}
        self.assertNotIn("hid", ctrls)
        self.assertFalse(ctrls["dis"].enabled)
        self.assertEqual(ctrls["dis"].image, ("custom", "logo"))
        self.assertTrue(ctrls["Copy"].builtin)
        self.assertEqual((ctrls["Copy"].label, ctrls["Copy"].image), ("Copy", ("mso", "Copy")))
        self.assertEqual(ctrls["dyn"].label_dynamic, "GetCaption")
        self.assertEqual(ctrls["dyn"].image, ("dynamic", "GetImg"))
        self.assertFalse(ctrls["noimg"].show_image)
        self.assertEqual((ctrls["sp"].label, ctrls["sp"].image), ("Export", ("mso", "FileSave")))
        self.assertEqual(g.launcher.key, "dl")


class TestTabsAndBuiltins(unittest.TestCase):
    def test_custom_tab_appended_after_excel_builtin_tabs(self) -> None:
        rib = _ribbon('<tab id="t" label="MINE"><group id="g" label="G"/></tab>')
        keys = [t.key for t in rib.tabs]
        self.assertEqual(keys[0], "TabHome")
        self.assertEqual(keys[-1], "t")
        self.assertNotIn("TabDeveloper", keys)  # hidden by default in Excel

    def test_insert_after_and_before_mso_for_tabs_and_groups(self) -> None:
        rib = _ribbon(
            '<tab id="t" label="T" insertBeforeMso="TabInsert"/>'
            '<tab idMso="TabHome">'
            '<group id="g" label="G" insertAfterMso="GroupFont"/>'
            '<group id="g0" label="G0" insertBeforeMso="GroupClipboard"/>'
            '<group idMso="GroupStyles" visible="false"/>'
            '<group id="gx" label="GX" insertAfterMso="NoSuchGroup"/>'
            "</tab>"
        )
        self.assertEqual([t.key for t in rib.tabs][:3], ["TabHome", "t", "TabInsert"])
        home = rib.tabs[0]
        self.assertEqual(
            [g.key for g in home.groups],
            ["g0", "GroupClipboard", "GroupFont", "g", "GroupAlignmentExcel", "GroupNumber",
             "GroupCells", "GroupEditingExcel", "gx"],
        )
        self.assertTrue(any("NoSuchGroup" in n for n in rib.notes))

    def test_start_from_scratch_and_builtin_tab_visibility(self) -> None:
        rib = _ribbon(
            '<tab idMso="TabData" visible="true"/><tab idMso="TabView"/>'
            '<tab id="t" label="T"/>',
            ribbon_attrs='startFromScratch="true"',
        )
        self.assertTrue(rib.start_from_scratch)
        self.assertEqual([t.key for t in rib.tabs], ["TabData", "t"])
        hidden = _ribbon('<tab idMso="TabHome" visible="false"/><tab idMso="TabDeveloper" visible="true"/>')
        keys = [t.key for t in hidden.tabs]
        self.assertNotIn("TabHome", keys)
        self.assertIn("TabDeveloper", keys)

    def test_builtin_group_cloned_into_custom_tab(self) -> None:
        rib = _ribbon('<tab id="t" label="T"><group idMso="GroupFont"/></tab>')
        grp = rib.tabs[-1].groups[0]
        self.assertTrue(grp.builtin)
        self.assertEqual(grp.label, "Font")

    def test_other_hosts_have_no_excel_builtins(self) -> None:
        rib = _ribbon('<tab idMso="TabHome"><group id="g" label="G"/></tab>', host="word")
        self.assertEqual([t.key for t in rib.tabs], ["TabHome"])
        self.assertEqual([g.key for g in rib.tabs[0].groups], ["TabHome:builtin", "g"])


class TestOtherCompartments(unittest.TestCase):
    def test_qat_contextual_commands_backstage(self) -> None:
        rib = build_ribbon_preview(
            f"<customUI {NS}><commands><command idMso=\"FileSave\" onAction=\"MySave\"/>"
            '<command idMso="FilePrint" enabled="false"/></commands>'
            "<ribbon><qat><documentControls><button idMso=\"FileSave\"/></documentControls></qat>"
            '<tabs/><contextualTabs><tabSet idMso="TabSetTableToolsExcel">'
            '<tab id="ct" label="Helper"><group id="cg" label="CG"/></tab></tabSet>'
            "</contextualTabs></ribbon><backstage/></customUI>"
        )
        self.assertEqual(rib.commands, [("FileSave", "MySave"), ("FilePrint", "disabled")])
        self.assertTrue(rib.has_backstage)
        self.assertEqual([c.key for c in rib.qat], ["FileSave"])
        ctx = rib.tabs[-1]
        self.assertEqual((ctx.key, ctx.contextual_set), ("ct", "TabSetTableToolsExcel"))

    def test_errors_and_empty_input(self) -> None:
        self.assertEqual(build_ribbon_preview("").tabs, [])
        self.assertTrue(build_ribbon_preview("<customUI><ribbon>").errors)
        self.assertTrue(build_ribbon_preview("<other/>").errors)
        no_ribbon = build_ribbon_preview(f"<customUI {NS}/>")
        self.assertEqual(no_ribbon.tabs[0].key, "TabHome")

    def test_office_2007_namespace_and_fixtures(self) -> None:
        rib = build_ribbon_preview(
            '<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui"><ribbon><tabs>'
            '<tab id="t" label="T"><group id="g" label="G"><button id="b"/></group></tab>'
            "</tabs></ribbon></customUI>"
        )
        self.assertEqual(rib.tabs[-1].groups[0].columns[0].rows[0].items[0].key, "b")
        for name, xml in ROUNDTRIP_XML.items():
            self.assertEqual(build_ribbon_preview(xml).errors, [], name)


if __name__ == "__main__":
    unittest.main()
