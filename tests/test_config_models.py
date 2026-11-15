import os
import re
import unittest

from tests import ROUNDTRIP_XML, create_default_ribbon_model
from ribbon_studio import config, constants
from ribbon_studio.core import validate_ribbon_xml, xml_to_model
from ribbon_studio.models import RibbonNode, safe_xml_id


def _relative_luminance(hex_color: str) -> float:
    h = hex_color.lstrip("#")
    r, g, b = (int(h[i : i + 2], 16) / 255.0 for i in (0, 2, 4))

    def lin(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b)


def _contrast_ratio(fg: str, bg: str) -> float:
    l1 = _relative_luminance(fg)
    l2 = _relative_luminance(bg)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


class TestConfigAndTheme(unittest.TestCase):
    def test_resource_path_resolves_assets(self) -> None:
        ico = config.resource_path("assets/app.ico")
        self.assertTrue(os.path.exists(ico), f"Expected icon asset at {ico}")

    def test_wcag_contrast_ratios_hold(self) -> None:
        editor_bg = "#fbfcfe"
        xml_tokens = [
            ("C_XML_TAG", config.C_XML_TAG),
            ("C_XML_ATTR", config.C_XML_ATTR),
            ("C_XML_STRING", config.C_XML_STRING),
            ("C_XML_COMMENT", config.C_XML_COMMENT),
            ("C_XML_BRACKET", config.C_XML_BRACKET),
        ]
        for name, fg in xml_tokens:
            self.assertGreaterEqual(
                _contrast_ratio(fg, editor_bg), 4.5, f"{name} fails AA on editor bg"
            )
            self.assertGreaterEqual(
                _contrast_ratio(fg, config.C_SEL_BG), 4.5, f"{name} fails AA on selection bg"
            )

        self.assertGreaterEqual(_contrast_ratio(config.C_SEL_FG, config.C_SEL_BG), 4.5)
        # Primary buttons (Open, Save, OK, Assign...): white text on dark blue, hover and disabled
        for fg, bg in (
            ("#ffffff", config.C_ACCENT),
            ("#ffffff", config.C_ACCENT_HOVER),
            ("#ffffff", config.C_SUCCESS),
        ):
            self.assertGreaterEqual(_contrast_ratio(fg, bg), 4.5, f"{fg} on {bg} fails AA")
        self.assertGreaterEqual(_contrast_ratio(config.C_GUTTER_FG, config.C_GUTTER_BG), 4.5)
        self.assertGreaterEqual(
            _contrast_ratio(config.C_GUTTER_ACTIVE_FG, config.C_GUTTER_ACTIVE_BG), 4.5
        )
        vba_tokens = [
            ("C_VBA_KEYWORD", config.C_VBA_KEYWORD),
            ("C_VBA_TYPE", config.C_VBA_TYPE),
            ("C_VBA_PROC", config.C_VBA_PROC),
            ("C_VBA_STRING", config.C_VBA_STRING),
            ("C_VBA_COMMENT", config.C_VBA_COMMENT),
            ("C_VBA_NUMBER", config.C_VBA_NUMBER),
        ]
        for name, fg in vba_tokens:
            self.assertGreaterEqual(
                _contrast_ratio(fg, editor_bg), 4.5, f"{name} fails AA on editor bg"
            )
            self.assertGreaterEqual(
                _contrast_ratio(fg, config.C_SEL_BG), 4.5, f"{name} fails AA on selection bg"
            )
        self.assertGreaterEqual(_contrast_ratio("#ffffff", config.C_ACCENT), 4.5)
        self.assertGreaterEqual(_contrast_ratio("#ffffff", config.C_SUCCESS), 4.5)
        self.assertGreaterEqual(_contrast_ratio("#ffffff", config.C_WARNING), 4.5)
        self.assertGreaterEqual(_contrast_ratio(config.C_DANGER, "#fee2e2"), 4.5)
        self.assertGreaterEqual(_contrast_ratio(config.C_BTN_NORMAL_FG, config.C_BTN_NORMAL_BG), 4.5)
        from ribbon_studio.ui.widgets import BUTTON_DISABLED_FG

        self.assertGreaterEqual(_contrast_ratio(BUTTON_DISABLED_FG["primary"], config.C_ACCENT), 3.0)
        self.assertGreaterEqual(_contrast_ratio(config.C_DANGER, config.C_BTN_DANGER_HOVER), 4.5)


class TestConstantsAndTemplates(unittest.TestCase):
    def test_roundtrip_xml_fixtures_are_valid_and_parseable(self) -> None:
        self.assertGreaterEqual(len(ROUNDTRIP_XML), 2)
        for tpl_name, xml_code in ROUNDTRIP_XML.items():
            issues = validate_ribbon_xml(xml_code)
            critical = [i for i in issues if "[Syntax Error]" in i or "[Duplicate ID]" in i]
            self.assertEqual(critical, [], f"Sample '{tpl_name}' has errors: {critical}")
            model, errors = xml_to_model(xml_code)
            self.assertEqual(errors, [], f"Sample '{tpl_name}' failed to parse: {errors}")
            self.assertGreater(len(model.children), 0)

    def test_icon_and_builtin_tab_lists(self) -> None:
        self.assertGreater(len(constants.COMMON_ICONS), 100)
        self.assertEqual(constants.COMMON_ICONS, sorted(constants.COMMON_ICONS))
        excel_tabs = [tab_id for tab_id, *_ in constants.EXCEL_BUILTIN_RIBBON]
        self.assertIn("TabHome", excel_tabs)
        self.assertIn("TabHome", [tab_id for tab_id, _ in constants.COMMON_BUILTIN_TABS])

    def test_constants_contain_no_vietnamese_diacritics(self) -> None:
        diacritics_re = re.compile(r"[\u00c0-\u024f\u1e00-\u1eff]")
        for tab_id, desc, *_ in constants.EXCEL_BUILTIN_RIBBON + constants.COMMON_BUILTIN_TABS:
            self.assertIsNone(
                diacritics_re.search(f"{tab_id} {desc}"),
                f"Builtin tab '{tab_id}' contains non-English diacritics: {desc}",
            )


class TestRibbonNodeModel(unittest.TestCase):
    def test_safe_xml_id_normalization(self) -> None:
        self.assertEqual(safe_xml_id("Quản Lý Dữ Liệu 01!"), "QuanLyDuLieu01")
        self.assertEqual(safe_xml_id("123Report", prefix="btn_"), "btn_123Report")
        self.assertEqual(safe_xml_id("", prefix="id", suffix="_1"), "idItem_1")
        self.assertEqual(safe_xml_id("!!!", prefix="fallback"), "fallback")

    def test_hierarchy_add_remove_and_summaries(self) -> None:
        root = RibbonNode("root", "customUI")
        tab = RibbonNode("tab", "tab1", "Tools")
        grp = RibbonNode("group", "grp1", "Actions")
        btn1 = RibbonNode("button", "b1", "First")
        btn2 = RibbonNode("button", "b2", "Second")

        root.add_child(tab)
        tab.add_child(grp)
        grp.add_child(btn2)
        grp.add_child(btn1, index=0)

        self.assertIs(tab.parent, root)
        self.assertIs(grp.parent, tab)
        self.assertEqual([c.node_id for c in grp.children], ["b1", "b2"])

        grp.remove_child(btn1)
        self.assertIsNone(btn1.parent)
        self.assertEqual([c.node_id for c in grp.children], ["b2"])

        btn2.attributes = {
            "onAction": "RunJob",
            "image": "customLogo",
            "size": "large",
            "supertip": "Run nightly sync",
        }
        summary = btn2.tooltip_summary()
        self.assertIn("RunJob()", summary)
        self.assertIn("images/customLogo.png", summary)
        self.assertIn("Run nightly sync", summary)

    def test_display_text_and_preserved_tags(self) -> None:
        builtin_tab = RibbonNode("tab", "TabHome")
        builtin_tab.attributes["idMso"] = "TabHome"
        self.assertEqual(builtin_tab.display_text(), "Tab: TabHome [built-in]")
        builtin_tab.label = "Home"
        self.assertEqual(builtin_tab.display_text(), "Tab: Home [built-in]")
        grp = RibbonNode("group", "g1", "Mine")
        grp.attributes["insertBeforeMso"] = "GroupFont"
        self.assertEqual(grp.display_text(), "Group: Mine (Before GroupFont)")

        rel_tab = RibbonNode("tab", "t2", "Analytics")
        rel_tab.attributes["insertAfterMso"] = "TabData"
        self.assertEqual(rel_tab.display_text(), "Tab: Analytics (After TabData)")

        sep = RibbonNode("separator", "s1")
        self.assertEqual(sep.display_text(), "Separator")

        root = RibbonNode("root", "customUI")
        root.preserved_blocks["qat"] = "<qat/>"
        root.preserved_blocks["backstage"] = "<backstage/>"
        self.assertEqual(root.active_preserved_tags(), ["<qat>", "<backstage>"])

    def test_default_ribbon_model_integrity(self) -> None:
        model = create_default_ribbon_model()
        self.assertEqual(model.node_type, "root")
        tabs = [n for n in model.children if n.node_type == "tab"]
        self.assertEqual(len(tabs), 1)
        groups = tabs[0].children
        self.assertEqual(len(groups), 1)
        ctrl_types = [c.node_type for c in groups[0].children]
        self.assertEqual(ctrl_types, ["button", "separator", "dropDown", "editBox"])


if __name__ == "__main__":
    unittest.main()
