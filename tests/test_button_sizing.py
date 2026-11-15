"""All studio buttons share one size (main window + every popup); status text is not bold."""

import tkinter as tk
import unittest

from tests import status_color, status_line
from ribbon_studio.models import RibbonNode
from ribbon_studio.ui import RibbonDesignerStudio
from ribbon_studio.ui.dialogs import (
    CustomIconManagerDialog,
    DropdownItemsDialog,
    IconPickerDialog,
    NewNodeDialog,
)
from ribbon_studio.ui.macro_manager import MacroManagerDialog
from ribbon_studio.ui.widgets import (
    BUTTON_PADX,
    BUTTON_PADY,
    button_icon_size,
    create_studio_button,
    icon_size_for,
)


def _buttons(widget) -> list[tk.Button]:
    found = []
    for child in widget.winfo_children():
        if isinstance(child, tk.Button):
            found.append(child)
        found.extend(_buttons(child))
    return found


class TestUniformButtonSize(unittest.TestCase):
    def setUp(self) -> None:
        self.studio = RibbonDesignerStudio()
        self.studio.withdraw()
        self.studio.update_idletasks()

    def tearDown(self) -> None:
        if self.studio.winfo_exists():
            self.studio.destroy()

    def test_every_button_has_the_same_padding_and_height(self) -> None:
        studio = self.studio
        dd = RibbonNode("dropDown", "dd1", "DD")
        dialogs = [
            IconPickerDialog(studio, current_icon="HappyFace"),
            CustomIconManagerDialog(studio),
            DropdownItemsDialog(studio, dd),
            NewNodeDialog(studio, "New Group", "group", set(), builtin_tabs=studio.builtin_tabs()),
            MacroManagerDialog(studio),
        ]
        try:
            studio.update_idletasks()
            buttons = _buttons(studio)
            for dlg in dialogs:
                buttons.extend(_buttons(dlg))
            self.assertGreater(len(buttons), 20)

            heights = {}
            for btn in buttons:
                self.assertEqual(int(str(btn.cget("padx"))), BUTTON_PADX, btn.cget("text"))
                self.assertEqual(int(str(btn.cget("pady"))), BUTTON_PADY, btn.cget("text"))
                heights.setdefault(btn.winfo_reqheight(), []).append(btn.cget("text").strip())
            self.assertEqual(len(heights), 1, f"button heights differ: {heights}")
        finally:
            for dlg in dialogs:
                if dlg.winfo_exists():
                    dlg.destroy()

    def test_dialog_buttons_keep_full_height_when_the_dialog_is_small(self) -> None:
        studio = self.studio
        dialogs = [
            CustomIconManagerDialog(studio),
            DropdownItemsDialog(studio, RibbonNode("dropDown", "dd1", "DD")),
        ]
        try:
            for dlg in dialogs:
                dlg.geometry("540x260")  # much shorter than the default
                dlg.update()
                for btn in _buttons(dlg):
                    self.assertEqual(
                        btn.winfo_height(), btn.winfo_reqheight(), f"{type(dlg).__name__}: {btn.cget('text')}"
                    )
        finally:
            for dlg in dialogs:
                if dlg.winfo_exists():
                    dlg.destroy()

    def test_status_message_is_not_bold(self) -> None:
        self.assertNotIn("bold", str(self.studio.lbl_status.cget("font")))


class TestButtonIconsScaleWithDpi(unittest.TestCase):
    def test_icon_size_rule(self) -> None:
        # 100%: Segoe UI 9pt line ~15 px -> 16; 150% (this dev display): line 25 -> 24
        self.assertEqual(icon_size_for(1.0, 15), 16)
        self.assertEqual(icon_size_for(1.5, 25), 24)
        self.assertEqual(icon_size_for(2.0, 30), 30)
        self.assertEqual(icon_size_for(2.0, 26), 26)  # capped by the text line: same height

    def test_buttons_are_text_only_and_centred(self) -> None:
        import tkinter.font as tkfont

        root = tk.Tk()
        root.withdraw()
        try:
            size = button_icon_size(root)
            line = tkfont.Font(root=root, family="Segoe UI", size=9).metrics("linespace")
            self.assertLessEqual(size, max(16, line))
            short = create_studio_button(root, "OK")
            long = create_studio_button(root, "Validate Schema", variant="primary")
            for btn in (short, long):
                # only the invisible spacer image (1 px wide, one row tall) - no icon
                img = btn.cget("image")
                self.assertEqual(int(root.tk.call("image", "width", img)), 1)
                self.assertEqual(int(root.tk.call("image", "height", img)), size)
                self.assertEqual(str(btn.cget("compound")), "center")
                self.assertEqual(str(btn.cget("anchor")), "center")
                self.assertEqual(btn.cget("text"), btn.cget("text").strip())
            self.assertEqual(short.winfo_reqheight(), long.winfo_reqheight())
        finally:
            root.destroy()

    def test_studio_buttons_have_no_icons(self) -> None:
        spacer_w = {1}
        studio = RibbonDesignerStudio()
        studio.withdraw()
        try:
            for btn in _buttons(studio):
                if btn.master is studio.tree:
                    continue  # the tree's hover arrow keeps its icon (tree + menus keep icons)
                img = btn.cget("image")
                self.assertIn(int(studio.tk.call("image", "width", img)), spacer_w, btn.cget("text"))
                self.assertEqual(btn.cget("text"), btn.cget("text").strip())
        finally:
            studio.destroy()


class TestTopBarLayoutAndScrollbars(unittest.TestCase):
    def setUp(self) -> None:
        self.studio = RibbonDesignerStudio()  # mapped: real x positions are needed
        self.studio.update()

    def tearDown(self) -> None:
        if self.studio.winfo_exists():
            self.studio.destroy()

    def test_explorer_header_holds_open_save_and_status_line_is_one_plain_line(self) -> None:
        s = self.studio
        header = s.btn_open.master
        xs = [b.winfo_rootx() for b in (s.btn_open, s.btn_save)]
        self.assertEqual(xs, sorted(xs))  # Open -> Save
        self.assertLessEqual(xs[0] - header.winfo_rootx(), 2)  # flush with the left edge
        self.assertFalse(hasattr(s, "btn_save_as"))

        # one line on the window background, above the panes; never a 2nd line
        lbl = s.lbl_status
        self.assertEqual(lbl.cget("bg"), lbl.master.cget("bg"))
        self.assertLess(lbl.winfo_rooty(), s.workspace.winfo_rooty())
        height_before = lbl.winfo_height()
        s.set_message("Saved: Report_CustomUI.xlsm\nsecond line", level="success",
                      detail="Output: C:\\docs\\Report_CustomUI.xlsm\nOriginal: C:\\docs\\Report.xlsm")
        s.update()
        self.assertEqual(status_line(s), "Saved: Report_CustomUI.xlsm · second line")
        self.assertNotIn("\n", status_line(s))
        self.assertEqual(lbl.winfo_height(), height_before)  # the header never jumps
        # the detail is kept for the hover card only
        self.assertIn("Original:", lbl._hover_tooltip.resolve_text())
        s.set_message("Ready")
        self.assertEqual(lbl._hover_tooltip.resolve_text(), "")

        # no app title in the window body (the title bar carries it)
        app_name = s.title().split(" v")[0]
        texts = []
        stack = [s.main_container]
        while stack:
            w = stack.pop()
            stack.extend(w.winfo_children())
            if isinstance(w, tk.Label):
                texts.append(w.cget("text"))
        self.assertNotIn(app_name, texts)

    def test_workspace_splitter_defaults_30_70_keeps_dragged_ratio_and_minimums(self) -> None:
        s = self.studio
        ws = s.workspace
        self.assertIsInstance(ws, tk.PanedWindow)
        self.assertEqual(list(map(str, ws.panes())), [str(s.left_pane), str(s.right_pane)])

        def resize(width: int) -> None:
            s.state("normal")
            s.geometry(f"{width}x720+20+20")
            s.update()

        resize(1280)
        self.assertAlmostEqual(s.left_pane.winfo_width() / ws.winfo_width(), 0.30, delta=0.01)

        # user drags the splitter to ~45 %, then the window is resized: the ratio is kept
        ws.sash_place(0, int(ws.winfo_width() * 0.45), 1)
        s.update()
        s._remember_split_ratio()
        resize(1200)
        self.assertAlmostEqual(s.left_pane.winfo_width() / ws.winfo_width(), 0.45, delta=0.01)

        # narrow window: both panes keep their minimum width
        s._split_ratio = 0.05
        s._split_last_width = 0
        resize(1040)
        self.assertGreaterEqual(s.left_pane.winfo_width(), 320)
        self.assertGreaterEqual(s.right_pane.winfo_width(), 420)

    def test_scrollbars_are_slightly_thicker(self) -> None:
        s = self.studio
        for name in ("Vertical.TScrollbar", "Horizontal.TScrollbar"):
            self.assertEqual(int(str(s.tk.call("ttk::style", "lookup", name, "-arrowsize"))), 14)
        self.assertGreaterEqual(s.tree_scroll.winfo_width(), 14)


if __name__ == "__main__":
    unittest.main()
