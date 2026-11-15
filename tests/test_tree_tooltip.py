"""Tree tooltips: shown only after resting on a row, stable within it, quiet after a click."""

import time
import types
import unittest
from unittest import mock

from ribbon_studio.ui import MacroManagerDialog, RibbonDesignerStudio
from ribbon_studio.ui.main_window import (
    _TREE_TIP_DELAY_MS,
    _TREE_TIP_FOLLOW_MS,
    _TREE_TIP_GUARD_TAG,
)
from tests import answer_add_dialogs, load_starter_design


class TestTreeTooltipDelay(unittest.TestCase):
    def setUp(self) -> None:
        self.studio = RibbonDesignerStudio()  # kept mapped: row geometry (bbox) needs it
        load_starter_design(self.studio)
        self.studio.update()
        self.tip = self.studio.hover_tooltip
        nodes = list(self.studio._node_map.values())
        self.row_a = self.studio._item_map[next(n for n in nodes if n.node_type == "button")]
        self.row_b = self.studio._item_map[next(n for n in nodes if n.node_type == "dropDown")]

    def tearDown(self) -> None:
        if self.studio.winfo_exists():
            self.studio.destroy()

    def _move(self, item_id: str, dx: int = 5) -> None:
        x, y, _w, h = self.studio.tree.bbox(item_id)
        self.studio._on_tree_motion(
            types.SimpleNamespace(x=x + dx, y=y + h // 2, x_root=0, y_root=0)
        )

    def _pump(self, ms: int) -> None:
        end = time.monotonic() + ms / 1000
        while time.monotonic() < end:
            self.studio.update()
            time.sleep(0.01)

    def test_tooltip_waits_for_the_pointer_to_rest(self) -> None:
        self._move(self.row_a)
        self.assertIsNone(self.tip.tip_window)  # nothing while just passing over
        self._pump(_TREE_TIP_DELAY_MS + 250)
        self.assertIsNotNone(self.tip.tip_window)

    def test_moving_within_the_same_row_keeps_the_same_card(self) -> None:
        self._move(self.row_a)
        self._pump(_TREE_TIP_DELAY_MS + 250)
        card = self.tip.tip_window
        for dx in (20, 40, 60):
            self._move(self.row_a, dx=dx)
        self.assertIs(self.tip.tip_window, card)  # not destroyed / recreated on each move

    def test_next_row_follows_quickly_after_a_visible_tooltip(self) -> None:
        self._move(self.row_a)
        self._pump(_TREE_TIP_DELAY_MS + 250)
        with mock.patch.object(self.tip, "schedule") as schedule:
            self._move(self.row_b)
        self.assertEqual(schedule.call_args.kwargs["delay_ms"], _TREE_TIP_FOLLOW_MS)

    def test_first_hover_uses_the_full_delay(self) -> None:
        with mock.patch.object(self.tip, "schedule") as schedule:
            self._move(self.row_a)
        self.assertEqual(schedule.call_args.kwargs["delay_ms"], _TREE_TIP_DELAY_MS)

    def test_click_hides_and_keeps_quiet_until_leaving_the_row(self) -> None:
        tree = self.studio.tree
        self.assertEqual(tree.bindtags()[0], _TREE_TIP_GUARD_TAG)  # runs before tree handlers
        self._move(self.row_a)
        self._pump(_TREE_TIP_DELAY_MS + 250)
        _x, y, _w, h = tree.bbox(self.row_a)
        self.studio._suppress_tree_tooltip(types.SimpleNamespace(y=y + h // 2))
        self.assertIsNone(self.tip.tip_window)

        with mock.patch.object(self.tip, "schedule") as schedule:
            self._move(self.row_a, dx=30)  # still on the clicked row
        schedule.assert_not_called()
        with mock.patch.object(self.tip, "schedule") as schedule:
            self._move(self.row_b)  # a new row: normal (slow) delay again
        self.assertEqual(schedule.call_args.kwargs["delay_ms"], _TREE_TIP_DELAY_MS)

    def test_leaving_the_tree_or_rebuilding_it_hides_pending_and_visible_tooltips(self) -> None:
        self._move(self.row_a)
        self.studio._on_tree_leave()
        self._pump(_TREE_TIP_DELAY_MS + 250)
        self.assertIsNone(self.tip.tip_window)  # pending timer was cancelled

        self._move(self.row_a)
        self._pump(_TREE_TIP_DELAY_MS + 250)
        self.assertIsNotNone(self.tip.tip_window)
        self.studio.refresh_tree_view()
        self.assertIsNone(self.tip.tip_window)


class TestTreeHoverStylesAndSpacing(unittest.TestCase):
    def setUp(self) -> None:
        self.studio = RibbonDesignerStudio()  # mapped: overlay placement needs row geometry
        load_starter_design(self.studio)
        self.studio.update()
        self.tree = self.studio.tree
        self.tab_row = self.studio._item_map[self.studio.ribbon_model.children[0]]

    def tearDown(self) -> None:
        if self.studio.winfo_exists():
            self.studio.destroy()

    def _motion(self, x: int, y: int) -> None:
        self.studio._on_tree_motion(types.SimpleNamespace(x=x, y=y, x_root=0, y_root=0))
        self.studio.update_idletasks()

    def _indicator_x(self, item_id: str) -> tuple[int, int]:
        _x, y, w, h = self.tree.bbox(item_id)
        mid = y + h // 2
        for x in range(0, w):
            if self.tree.identify_element(x, mid) == "RibbonTree.indicator":
                return x + 4, mid
        self.fail("indicator not found")

    def test_actions_cell_gets_a_hover_style(self) -> None:
        btn = self.studio._tree_hover_btn
        cx, cy, cw, ch = self.tree.bbox(self.tab_row, "actions")
        self._motion(cx + cw // 2, cy + ch // 2)
        self.assertTrue(btn.winfo_ismapped())
        self.assertEqual(btn.cget("text"), "⋯")
        self.assertEqual(btn.cget("bg"), "#e2e8f0")
        # only the colors change: same font (no size / weight jump) as the tree cell
        tree_font = self.studio.tk.call("ttk::style", "lookup", "Treeview", "-font")
        self.assertEqual(
            self.studio.tk.call("font", "actual", btn.cget("font")),
            self.studio.tk.call("font", "actual", tree_font),
        )
        # moving onto the row name hides it again
        x, y, _w, h = self.tree.bbox(self.tab_row)
        self._motion(x + 120, y + h // 2)
        self.assertFalse(btn.winfo_ismapped())

        # clicking the highlighted ⋯ opens the row menu
        self._motion(cx + cw // 2, cy + ch // 2)
        with mock.patch("tkinter.Menu.tk_popup") as popup:
            self.studio._on_tree_hover_btn_click()
        popup.assert_called_once()

    def test_expand_collapse_arrow_gets_a_hover_style_and_toggles(self) -> None:
        btn = self.studio._tree_hover_btn
        ix, iy = self._indicator_x(self.tab_row)
        self.assertTrue(self.tree.item(self.tab_row, "open"))
        self._motion(ix, iy)
        self.assertTrue(btn.winfo_ismapped())
        self.assertEqual(str(btn.cget("image")), str(self.studio.ui_icons["tree_arrow_down_hover"]))

        self.studio._on_tree_hover_btn_click()
        self.studio.update_idletasks()
        self.assertFalse(self.tree.item(self.tab_row, "open"))
        self.assertTrue(btn.winfo_ismapped())  # hover style survives the click
        self.assertEqual(str(btn.cget("image")), str(self.studio.ui_icons["tree_arrow_right_hover"]))
        self.studio._on_tree_hover_btn_click()
        self.studio.update_idletasks()
        self.assertTrue(self.tree.item(self.tab_row, "open"))
        self.assertTrue(btn.winfo_ismapped())
        self.assertEqual(str(btn.cget("image")), str(self.studio.ui_icons["tree_arrow_down_hover"]))

        self.studio._on_tree_leave()
        self.assertFalse(btn.winfo_ismapped())

    def _indicator_range(self, item_id: str) -> tuple[int, int, int]:
        _x, y, w, h = self.tree.bbox(item_id)
        mid = y + h // 2
        xs = [x for x in range(w) if self.tree.identify_element(x, mid) == "RibbonTree.indicator"]
        return xs[0], xs[-1] + 1, mid

    def _press(self, widget, x: int, y: int, t_ms: int) -> None:
        widget.event_generate("<ButtonPress-1>", x=x, y=y, time=t_ms)
        widget.event_generate("<ButtonRelease-1>", x=x, y=y, time=t_ms + 40)
        self.studio.update()

    def test_arrow_hover_never_overlaps_the_row_icon(self) -> None:
        left, right, mid = self._indicator_range(self.tab_row)
        self._motion(left + 4, mid)
        btn = self.studio._tree_hover_btn
        self.assertEqual(btn.winfo_x() + btn.winfo_width(), right)  # ends where the icon starts
        self.assertLessEqual(btn.winfo_x(), left)  # may extend into the empty indent
        self.assertEqual(btn.cget("anchor"), "e")  # arrow drawn on top of the native one

    def test_double_click_on_the_arrow_toggles_only_once(self) -> None:
        tree = self.tree
        left, _right, mid = self._indicator_range(self.tab_row)
        # native path (no hover overlay yet)
        start = bool(tree.item(self.tab_row, "open"))
        self._press(tree, left + 4, mid, 50_000)
        self._press(tree, left + 4, mid, 50_150)  # within the double-click time
        self.assertEqual(bool(tree.item(self.tab_row, "open")), not start)

        # overlay path
        self._motion(left + 4, mid)
        btn = self.studio._tree_hover_btn
        start = bool(tree.item(self.tab_row, "open"))
        self._press(btn, 5, 5, 60_000)
        self._press(btn, 5, 5, 60_150)
        self.assertEqual(bool(tree.item(self.tab_row, "open")), not start)

        # double-click on the row name still expands / collapses (once)
        _x, y, _w, h = tree.bbox(self.tab_row)
        start = bool(tree.item(self.tab_row, "open"))
        self.studio._hide_tree_hover_btn()
        self._press(tree, left + 80, y + h // 2, 70_000)
        self._press(tree, left + 80, y + h // 2, 70_150)
        self.assertEqual(bool(tree.item(self.tab_row, "open")), not start)

    def test_rebuilding_the_tree_keeps_collapsed_branches(self) -> None:
        studio = self.studio
        tab_node = studio.ribbon_model.children[0]
        group_node = tab_node.children[0]
        group_row = studio._item_map[group_node]
        self.tree.item(group_row, open=False)
        studio.select_node_in_tree(tab_node)
        studio.refresh_tree_view()  # e.g. after any edit
        self.assertFalse(self.tree.item(studio._item_map[group_node], "open"))
        self.assertTrue(self.tree.item(studio._item_map[tab_node], "open"))

        # adding a control into the collapsed group reveals the new control
        studio.select_node_in_tree(group_node)
        self.tree.item(studio._item_map[group_node], open=False)
        with answer_add_dialogs("Revealed"):
            studio.on_add_button()
        self.assertTrue(self.tree.item(studio._item_map[group_node], "open"))

    def test_menu_selects_and_focuses_its_row_before_opening(self) -> None:
        tree = self.tree
        btn_node = next(n for n in self.studio._node_map.values() if n.node_type == "button")
        btn_row = self.studio._item_map[btn_node]
        root = self.studio._doc_root_item
        seen: list[tuple] = []

        def capture(_menu, *_a, **_k):
            # state at the moment the (modal) popup opens
            seen.append((tree.selection(), tree.focus(), self.studio.selected_node))

        for row, via in ((btn_row, "right"), (root, "right"), (self.tab_row, "dots")):
            x, y, _w, h = tree.bbox(row)
            with mock.patch("tkinter.Menu.tk_popup", autospec=True, side_effect=capture):
                if via == "right":
                    self.studio._on_tree_right_click(
                        types.SimpleNamespace(x=x + 5, y=y + h // 2, x_root=0, y_root=0)
                    )
                else:
                    cx, cy, cw, ch = tree.bbox(row, "actions")
                    self.studio._on_tree_click(types.SimpleNamespace(x=cx + cw // 2, y=cy + ch // 2))
        self.assertEqual(seen[0], ((btn_row,), btn_row, btn_node))
        self.assertEqual(seen[1], ((root,), root, None))  # file row: no control stays targeted
        tab_node = self.studio.ribbon_model.children[0]
        self.assertEqual(seen[2], ((self.tab_row,), self.tab_row, tab_node))
        self.assertIs(self.studio.focus_get(), tree)

    def test_double_click_on_a_row_never_opens_rename(self) -> None:
        btn_node = next(n for n in self.studio._node_map.values() if n.node_type == "button")
        x, y, _w, h = self.tree.bbox(self.studio._item_map[btn_node])
        with mock.patch("ribbon_studio.ui.main_window.prompt_text_dialog") as prompt:
            self.studio._on_tree_double_click(types.SimpleNamespace(x=x + 60, y=y + h // 2))
        prompt.assert_not_called()

    def test_sash_cursor_never_sticks_on_the_panes(self) -> None:
        studio = self.studio
        studio.update()
        ws = studio.workspace
        sx, sy = ws.sash_coord(0)
        # Pointer on the sash (Tk sets the PanedWindow's own cursor), then the sash moves away
        # with no further motion on the PanedWindow - as at start-up.
        ws.event_generate("<Motion>", x=sx + 2, y=sy + 50)
        studio.update()
        self.assertEqual(str(ws.cget("cursor")), "sb_h_double_arrow")
        ws.sash_place(0, sx + 150, 1)
        studio.update()

        def effective_cursor(widget) -> str:
            while widget is not None:
                if str(widget.cget("cursor")):
                    return str(widget.cget("cursor"))
                widget = widget.master
            return ""

        for widget in (studio.tree, studio.left_pane, studio.right_pane, studio.txt_xml.master):
            self.assertNotEqual(effective_cursor(widget), "sb_h_double_arrow", str(widget))

    def test_rows_and_editor_lines_are_slightly_roomier(self) -> None:
        self.assertEqual(self.tree.bbox(self.tab_row)[3], 31)
        mgr = MacroManagerDialog(self.studio)
        for txt in (self.studio.txt_xml, mgr.txt_code):
            self.assertEqual(int(str(txt.cget("spacing1"))), 1)
            self.assertEqual(int(str(txt.cget("spacing3"))), 2)
        mgr.destroy()


if __name__ == "__main__":
    unittest.main()
