import os
import re
import unittest

from tests import ROUNDTRIP_XML, create_default_ribbon_model
from easy_ribbon_designer import config, constants
from easy_ribbon_designer.core import model_to_xml, validate_ribbon_model, validate_ribbon_xml, xml_to_model
from easy_ribbon_designer.models import RibbonNode, safe_xml_id


class TestConfigAndConstants(unittest.TestCase):
    def test_resource_path_resolves_assets(self) -> None:
        ico = config.resource_path("assets/app.ico")
        self.assertTrue(os.path.exists(ico), f"Expected icon asset at {ico}")

    def test_roundtrip_xml_fixtures_are_valid_and_parseable(self) -> None:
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

    def test_starter_templates_roundtrip_and_validate_cleanly(self) -> None:
        for key, (title, xml_code) in constants.STARTER_TEMPLATES.items():
            model, errors = xml_to_model(xml_code)
            self.assertEqual(errors, [], f"Template '{key}' ({title}) parse errors: {errors}")
            self.assertEqual(validate_ribbon_model(model), [], f"Template '{key}' model issues")
            regenerated = model_to_xml(model)
            self.assertEqual(validate_ribbon_xml(regenerated), [], f"Template '{key}' XML issues")

    def test_macro_regex_rejects_malformed_dotted_names(self) -> None:
        for valid in ("OnClick", "modMain.OnClick", "Book1.modMain.Run_1"):
            self.assertIsNotNone(constants.RE_MACRO_VALID.match(valid), valid)
        for invalid in ("mod.", ".OnClick", "a..b", "mod.123", "123Bad", "bad name"):
            self.assertIsNone(constants.RE_MACRO_VALID.match(invalid), invalid)


class TestRibbonNodeModel(unittest.TestCase):
    def test_rejected_cycle_leaves_tree_unchanged(self) -> None:
        root = RibbonNode("root", "root")
        tab = RibbonNode("tab", "tab")
        group = RibbonNode("group", "group")
        root.add_child(tab)
        tab.add_child(group)
        with self.assertRaises(ValueError):
            group.add_child(root)
        with self.assertRaises(ValueError):
            group.add_child(group)
        self.assertEqual(root.children, [tab])
        self.assertEqual(tab.children, [group])
        self.assertIsNone(root.parent)
        self.assertIs(group.parent, tab)

    def test_clone_isolates_nested_metadata(self) -> None:
        root = RibbonNode("root", "root")
        child = RibbonNode("tab", "tab")
        root.add_child(child)
        root.preserved_blocks["customui_attribs"]["onLoad"] = "Original"
        child.attributes["_metadata"] = [{"value": "Original"}]
        cloned = root.clone()
        cloned.preserved_blocks["customui_attribs"]["onLoad"] = "Changed"
        cloned.children[0].attributes["_metadata"][0]["value"] = "Changed"
        self.assertEqual(root.preserved_blocks["customui_attribs"]["onLoad"], "Original")
        self.assertEqual(child.attributes["_metadata"][0]["value"], "Original")

    def test_safe_xml_id_normalization(self) -> None:
        self.assertEqual(safe_xml_id("Quản Lý Dữ Liệu 01!"), "QuanLyDuLieu01")
        self.assertEqual(safe_xml_id("123Report", prefix="btn_"), "btn_123Report")
        self.assertEqual(safe_xml_id("", prefix="id", suffix="_1"), "idItem_1")
        self.assertEqual(safe_xml_id("!!!", prefix="fallback"), "fallback")

    def test_hierarchy_add_remove_and_tree_columns(self) -> None:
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
        }
        self.assertEqual(btn2.tree_macro(), "RunJob")
        self.assertFalse(hasattr(btn2, "tree_info"))

    def test_display_text_and_preserved_tags(self) -> None:
        builtin_tab = RibbonNode("tab", "TabHome")
        builtin_tab.attributes["idMso"] = "TabHome"
        self.assertEqual(builtin_tab.display_text(), "Tab: TabHome [built-in]")
        builtin_tab.label = "Home"
        self.assertEqual(builtin_tab.display_text(), "Tab: Home [built-in]")

        sep = RibbonNode("separator", "s1")
        self.assertEqual(sep.display_text(), "Separator: ───────────────────")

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

    def test_add_child_detaches_from_previous_parent(self) -> None:
        g1 = RibbonNode("group", "g1", "One")
        g2 = RibbonNode("group", "g2", "Two")
        btn = RibbonNode("button", "b1", "Move Me")
        g1.add_child(btn)
        g2.add_child(btn)
        self.assertNotIn(btn, g1.children)
        self.assertEqual(g2.children, [btn])
        self.assertIs(btn.parent, g2)


if __name__ == "__main__":
    unittest.main()
