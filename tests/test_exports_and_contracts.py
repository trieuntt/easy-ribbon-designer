from pathlib import Path
import re
import tkinter as tk
from tkinter import ttk
import unittest

import app as top_app
import ribbon_studio
from ribbon_studio import config, constants, core, models, ui
from ribbon_studio.ui import UIIconVault
from tests import load_starter_design


class TestPackageExportsAndContracts(unittest.TestCase):
    def test_top_level_and_subpackage_all_exports_resolve(self) -> None:
        for mod in (top_app, ribbon_studio, config, constants, models, core, ui):
            if hasattr(mod, "__all__"):
                for symbol in mod.__all__:
                    self.assertTrue(
                        hasattr(mod, symbol), f"{mod.__name__} missing __all__ symbol '{symbol}'"
                    )

        # Verify identity parity between top-level app.py facade and package internals
        self.assertIs(top_app.RibbonDesignerStudio, ui.RibbonDesignerStudio)
        self.assertIs(top_app.RibbonNode, models.RibbonNode)
        self.assertIs(top_app.model_to_xml, core.model_to_xml)
        self.assertIs(top_app.xml_to_model, core.xml_to_model)
        self.assertIs(top_app.read_vba_project_com, core.read_vba_project_com)
        self.assertIs(top_app.parse_vba_procedures, core.parse_vba_procedures)

    def test_icon_vault_has_all_required_keys_and_rebinds_across_tk_roots(self) -> None:
        required_keys = {
            "tab",
            "tab_builtin",
            "group",
            "button",
            "separator",
            "dropdown",
            "editbox",
            "menu",
            "checkbox",
            "togglebutton",
            "item",
            "shield",
            "qat",
            "contextual",
            "backstage",
            "macro",
            "size",
            "eye",
            "star",
            "search",
            "image",
            "clear",
            "id",
            "rename",
            "position",
            "manage_items",
            "move_up",
            "move_down",
            "delete",
            "jump_xml",
            "open_file",
            "save",
            "clean_ui",
            "sync",
            "validate",
            "format_xml",
            "copy",
            "supertip",
            "vba_scan",
            "tick",
            "check_on",
            "check_off",
            "radio_on",
            "radio_off",
            "insert_after",
            "insert_before",
            "tree_arrow_right",
            "tree_arrow_down",
            "add_tab",
            "add_group",
            "add_button",
            "add_dropdown",
            "add_editbox",
            "add_separator",
        }
        imgs = UIIconVault._generate_images()
        self.assertTrue(
            required_keys.issubset(imgs.keys()),
            f"Missing UI icons: {required_keys - set(imgs.keys())}",
        )

        # Ensure PhotoImage cache rebuilds cleanly when Tk roots are recreated sequentially
        root1 = tk.Tk()
        root1.withdraw()
        photos1 = UIIconVault.get_photos()
        self.assertGreater(photos1["vba_scan"].width(), 0)
        root1.destroy()

        root2 = tk.Tk()
        root2.withdraw()
        photos2 = UIIconVault.get_photos()
        self.assertIsNot(photos1, photos2)
        self.assertEqual(photos2["vba_scan"].width(), 16)
        root2.destroy()

    def test_all_referenced_ui_icon_literals_exist(self) -> None:
        imgs = UIIconVault._generate_images()
        ui_dir = Path(ui.__file__).resolve().parent
        pattern = re.compile(r'(?:ui|tree)_icons\["([a-zA-Z0-9_]+)"\]')
        missing: list[str] = []
        for py_file in ui_dir.glob("*.py"):
            content = py_file.read_text(encoding="utf-8")
            for key in pattern.findall(content):
                if key not in imgs:
                    missing.append(f"{py_file.name}:{key}")
        self.assertEqual(missing, [], f"Referenced missing UI icon keys: {missing}")

    def test_compact_dropdown_sizing_and_fonts(self) -> None:
        app = ui.RibbonDesignerStudio()
        app.withdraw()
        try:
            app.update_idletasks()
            st = ttk.Style(app)
            # splitlist: Tk returns a list object or a plain string depending on prior use
            pad = tuple(int(str(x)) for x in app.tk.splitlist(st.lookup("TCombobox", "padding")))
            self.assertEqual(pad, (8, 2, 4, 2))
            self.assertEqual(app._img_chevron_normal.width(), 16)
            self.assertEqual(app._img_chevron_normal.height(), 14)

            load_starter_design(app)
            mgr = ui.MacroManagerDialog(app)
            self.assertIn("10", str(mgr.cbo_control.cget("font")))
            mgr._dropdown.popup_for_combobox(mgr.cbo_control)
            app.update_idletasks()
            menu_items = [
                w for w in mgr._dropdown.container.winfo_children() if isinstance(w, tk.Label)
            ]
            self.assertGreater(len(menu_items), 0)
            self.assertIn("9", str(menu_items[0].cget("font")))
            self.assertEqual(int(str(menu_items[0].cget("padx"))), 10)
            self.assertEqual(int(str(menu_items[0].cget("pady"))), 3)
            mgr._dropdown.close()
            mgr.destroy()

            orig_wait = tk.Toplevel.wait_window
            tk.Toplevel.wait_window = lambda self, *a, **kw: None
            try:
                dlg = ui.NewNodeDialog(
                    app, "New Group in Built-in Tab", "group", set(), builtin_tabs=app.builtin_tabs()
                )
                app.update_idletasks()
                self.assertIn("10", str(dlg.cbo_tab.cget("font")))  # same size as Macro Manager
                dlg.destroy()
            finally:
                tk.Toplevel.wait_window = orig_wait
        finally:
            app.destroy()

    def test_symmetric_ui_icons_are_centered_and_balanced(self) -> None:
        imgs = UIIconVault._generate_images()
        self.assertEqual(len(imgs), 61)  # incl. tree_arrow_{right,down}_hover and macro status badges
        for key, img in imgs.items():
            self.assertEqual(img.size, (16, 16), key)
            self.assertEqual(img.mode, "RGBA", key)
            self.assertIsNotNone(img.getbbox(), key)

        sym_keys = (
            "tab_builtin",
            "group",
            "separator",
            "item",
            "size",
            "eye",
            "star",
            "position",
            "move_up",
            "move_down",
            "delete",
            "shield",
            "qat",
            "check_off",
            "radio_on",
            "radio_off",
            "tree_arrow_down",
            "tree_arrow_down_hover",
        )
        for key in sym_keys:
            px = imgs[key].load()
            for x in range(8):
                for y in range(16):
                    self.assertEqual(px[x, y], px[15 - x, y], f"{key} skewed at ({x}, {y})")

        for key in ("tree_arrow_right", "tree_arrow_right_hover"):
            tr = imgs[key].load()
            for x in range(16):
                for y in range(8):
                    self.assertEqual(tr[x, y], tr[x, 15 - y], f"{key} skewed vertically at ({x}, {y})")

        mu, md = imgs["move_up"].load(), imgs["move_down"].load()
        ia, ib = imgs["insert_after"].load(), imgs["insert_before"].load()
        for x in range(16):
            for y in range(16):
                self.assertEqual(mu[x, y], md[x, 15 - y], f"move arrow vertical mirror diff at ({x}, {y})")
                self.assertEqual(ia[x, y], ib[15 - x, y], f"insert arrow mirror diff at ({x}, {y})")


if __name__ == "__main__":
    unittest.main()
