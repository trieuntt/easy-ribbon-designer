import unittest
import tkinter as tk

from ribbon_studio.ui import code_panes
import ribbon_studio.ui as studio_ui


class TestPureVbaCodeSurface(unittest.TestCase):
    def test_xml_editor_pane_removed(self) -> None:
        self.assertFalse(hasattr(code_panes, "XmlEditorPane"))
        self.assertFalse(hasattr(studio_ui, "XmlEditorPane"))

    def test_vba_code_surface_highlights_and_destroys_cleanly(self) -> None:
        root = tk.Tk()
        root.withdraw()
        try:
            frame = tk.Frame(root)
            frame.pack(fill="both", expand=True)
            txt, gutter, hl = code_panes.build_code_editor_surface(
                frame, "vba", readonly=False, height=8
            )
            txt.insert("1.0", "Public Sub RunReport(control As IRibbonControl)\n    ' comment\nEnd Sub\n")
            hl.highlight()
            root.update_idletasks()
            self.assertTrue(txt.tag_ranges("vba_keyword"))
            self.assertTrue(txt.tag_ranges("vba_proc"))
            self.assertTrue(txt.tag_ranges("vba_type"))
            self.assertTrue(txt.tag_ranges("vba_comment"))
            self.assertNotIn("xml_tag", txt.tag_names())
        finally:
            root.destroy()


if __name__ == "__main__":
    unittest.main()
