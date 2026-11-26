import os
import sys
import tempfile
import types
import unittest
from unittest import mock
import zipfile

from ribbon_studio.core import (
    CallbackLinkReport,
    UnsupportedOfficeFormatError,
    VbaComError,
    VbaModuleInfo,
    VbaProcedureInfo,
    VbaProjectSnapshot,
    VbaProtectedError,
    VbaSignatureUpdateResult,
    VbaTrustAccessError,
    analyze_callback_links,
    parse_vba_procedures,
    plan_vba_signature_update,
    read_vba_project_com,
    update_vba_procedure_signature_com,
)


def _make_fake_vb_components(modules_spec: list[tuple[str, int, str]]):
    comps = []
    for name, mtype, src in modules_spec:
        lines = src.splitlines()
        code_mod = types.SimpleNamespace(
            CountOfLines=len(lines),
            Lines=lambda start, count, _src=src: _src,
        )
        comps.append(types.SimpleNamespace(Name=name, Type=mtype, CodeModule=code_mod))

    class FakeVBComponents:
        Count = len(comps)

        def Item(self, idx: int):
            return comps[idx - 1]

    return FakeVBComponents()


class TestVbaParser(unittest.TestCase):
    def test_parses_multiline_signatures_skips_api_and_comments(self) -> None:
        source = '''
Option Explicit
Public Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Rem Sub IgnoredRemSub()
' Sub IgnoredApostropheSub()

Public Sub OnExportData( _
    ByVal control As IRibbonControl)
    ' String with parens & quote: "hello ) ' world"
    MsgBox "OK (" & control.Id & ")"
End Sub

Sub QuickRefresh()
    Call OnExportData(Nothing)
End Sub

Private Sub HiddenWorker(ByVal flag As Boolean)
    Debug.Print flag
End Sub

Public Function CalcSum(ByVal x As Long, Optional ByVal y As Long = (2 + 3)) As Long
    CalcSum = x + y
End Function
'''
        procs = parse_vba_procedures(source, module_name="modRibbon", module_type=1)
        self.assertEqual(
            [p.name for p in procs],
            ["OnExportData", "QuickRefresh", "HiddenWorker", "CalcSum"],
        )

        p0, p1, p2, p3 = procs
        self.assertTrue(p0.is_standard_module)
        self.assertTrue(p0.is_ribbon_callback)
        self.assertTrue(p0.is_assignable)
        self.assertIn("MsgBox", p0.code_snippet)

        self.assertEqual(p1.visibility, "Public")
        self.assertTrue(p1.is_assignable)

        self.assertTrue(p2.is_assignable)  # Private Sub: becomes Public when assigned
        self.assertEqual(p3.kind, "Function")
        self.assertFalse(p3.is_assignable)
        self.assertIn("(2 + 3)", p3.params)

        dups = {"quickrefresh"}
        self.assertEqual(p0.assignment_name(dups), "OnExportData")
        self.assertEqual(p1.assignment_name(dups), "modRibbon.QuickRefresh")
        self.assertEqual(p0.assignment_name(dups, force_module_prefix=True), "modRibbon.OnExportData")

    def test_plan_vba_signature_update_all_control_types_and_guards(self) -> None:
        source = '''
Sub QuickRefresh()
End Sub

    Sub IndentedTask() ' keep note
    End Sub

Private Sub StealthCallback(ByVal control As IRibbonControl)
End Sub

Private Sub MultiArgSub( _
    ByVal yearNum As Long)
End Sub

Public Sub ReadyButton(Optional control As IRibbonControl)
End Sub

Public Function ComputeTotal() As Long
    ComputeTotal = 1
End Function
'''
        procs = {p.name: p for p in parse_vba_procedures(source, "modMain", module_type=1)}

        p_btn = plan_vba_signature_update(procs["QuickRefresh"], "button", source)
        self.assertTrue(p_btn.can_update and not p_btn.already_compatible)
        self.assertEqual(p_btn.new_declaration, "Public Sub QuickRefresh(Optional control As IRibbonControl)")
        self.assertFalse(p_btn.has_custom_params_warning)

        p_chk = plan_vba_signature_update(procs["QuickRefresh"], "checkBox", source)
        self.assertEqual(
            p_chk.new_declaration, "Public Sub QuickRefresh(control As IRibbonControl, pressed As Boolean)"
        )

        p_eb = plan_vba_signature_update(procs["QuickRefresh"], "editBox", source)
        self.assertEqual(
            p_eb.new_declaration, "Public Sub QuickRefresh(control As IRibbonControl, text As String)"
        )

        p_dd = plan_vba_signature_update(procs["QuickRefresh"], "dropDown", source)
        self.assertEqual(
            p_dd.new_declaration,
            "Public Sub QuickRefresh(control As IRibbonControl, id As String, index As Integer)",
        )

        p_ind = plan_vba_signature_update(procs["IndentedTask"], "button", source)
        self.assertEqual(
            p_ind.new_declaration,
            "    Public Sub IndentedTask(Optional control As IRibbonControl) ' keep note",
        )

        p_priv = plan_vba_signature_update(procs["StealthCallback"], "button", source)
        self.assertTrue(p_priv.can_update and not p_priv.already_compatible)
        self.assertTrue(p_priv.visibility_changed)
        self.assertEqual(p_priv.new_declaration, "Public Sub StealthCallback(ByVal control As IRibbonControl)")

        p_multi = plan_vba_signature_update(procs["MultiArgSub"], "toggleButton", source)
        self.assertTrue(p_multi.has_custom_params_warning)
        self.assertTrue(p_multi.visibility_changed)
        self.assertGreater(p_multi.decl_end_line, p_multi.start_line)

        p_ready = plan_vba_signature_update(procs["ReadyButton"], "button", source)
        self.assertTrue(p_ready.can_update and p_ready.already_compatible)

        p_func = plan_vba_signature_update(procs["ComputeTotal"], "button", source)
        self.assertFalse(p_func.can_update)

        sheet_procs = parse_vba_procedures("Sub SheetOnly()\nEnd Sub\n", "Sheet1", module_type=100)
        p_sheet = plan_vba_signature_update(sheet_procs[0], "button")
        self.assertFalse(p_sheet.can_update)

    def test_analyze_callback_links_matches_qualifiers_and_signatures(self) -> None:
        callbacks = [
            ("modMain.OnExport", "Export", "button"),
            ("onToggleFlag", "Toggle", "checkBox"),
            ("LegacySub", "Legacy", "button"),
            ("MissingSub", "Missing", "button"),
        ]
        empty_report = analyze_callback_links(callbacks, None)
        self.assertEqual(empty_report, CallbackLinkReport(total=4, linked=0, ready=0))

        snap = VbaProjectSnapshot(
            file_path="book.xlsm",
            host_app="excel",
            modules=[
                VbaModuleInfo(
                    name="modMain",
                    module_type=1,
                    procedures=[
                        VbaProcedureInfo("OnExport", "modMain", 1, "Sub", "Public", "control As IRibbonControl", 1, 2),
                        VbaProcedureInfo("OnToggleFlag", "modMain", 1, "Sub", "Public", "control As IRibbonControl, pressed As Boolean", 3, 4),
                        VbaProcedureInfo("LegacySub", "modMain", 1, "Sub", "Public", "", 5, 6),
                    ],
                )
            ],
        )
        report = analyze_callback_links(callbacks, snap)
        self.assertEqual(report.total, 4)
        self.assertEqual(report.linked, 3)
        self.assertEqual(report.ready, 2)
        self.assertEqual(report.missing, ("MissingSub",))
        self.assertEqual(report.incompatible, ("LegacySub",))


class TestComReader(unittest.TestCase):
    def _mock_pycom(self) -> tuple[types.SimpleNamespace, dict]:
        counts = {"init": 0, "uninit": 0}
        pycom = types.SimpleNamespace(
            CoInitialize=lambda: counts.__setitem__("init", counts["init"] + 1),
            CoUninitialize=lambda: counts.__setitem__("uninit", counts["uninit"] + 1),
        )
        return pycom, counts

    def test_format_validation_and_missing_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            xlsx = os.path.join(tmp, "plain.xlsx")
            with open(xlsx, "wb") as f:
                f.write(b"x")
            with self.assertRaises(UnsupportedOfficeFormatError):
                read_vba_project_com(xlsx)

            with self.assertRaises(FileNotFoundError):
                read_vba_project_com(os.path.join(tmp, "missing.xlsm"))

    def test_com_host_uses_openxml_structure_over_misnamed_extension(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            # 1. Word macro-enabled structure saved with .xlsm extension -> must open Word.Application
            word_as_xlsm = os.path.join(tmp, "actually_word.xlsm")
            with zipfile.ZipFile(word_as_xlsm, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr(
                    "[Content_Types].xml",
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                    '<Override PartName="/word/document.xml" '
                    'ContentType="application/vnd.ms-word.document.macroEnabled.main+xml"/>'
                    "</Types>",
                )
                zf.writestr("word/document.xml", "<document/>")
                zf.writestr("word/vbaProject.bin", b"VBA")

            # 2. Macro-free Word .docx saved with .docm extension -> must raise UnsupportedOfficeFormatError
            plain_docx_as_docm = os.path.join(tmp, "plain_renamed.docm")
            with zipfile.ZipFile(plain_docx_as_docm, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr(
                    "[Content_Types].xml",
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                    '<Override PartName="/word/document.xml" '
                    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                    "</Types>",
                )
                zf.writestr("word/document.xml", "<document/>")

            with self.assertRaises(UnsupportedOfficeFormatError):
                read_vba_project_com(plain_docx_as_docm)

            pycom, counts = self._mock_pycom()
            seen_prog_ids: list[str] = []
            doc_obj = types.SimpleNamespace(
                Close=lambda SaveChanges=0: None,
                VBProject=types.SimpleNamespace(
                    Protection=0,
                    VBComponents=_make_fake_vb_components(
                        [("NewMacros", 1, "Public Sub WordMacro(control As IRibbonControl)\nEnd Sub\n")]
                    ),
                ),
            )
            word_app = types.SimpleNamespace(
                Visible=True,
                AutomationSecurity=0,
                DisplayAlerts=0,
                Documents=types.SimpleNamespace(Open=lambda **kw: doc_obj),
                Quit=lambda: None,
            )

            def dispatch(prog_id: str):
                seen_prog_ids.append(prog_id)
                return word_app

            win32_client = types.SimpleNamespace(
                GetActiveObject=lambda prog_id: (_ for _ in ()).throw(RuntimeError("No active")),
                DispatchEx=dispatch,
            )
            pkg = types.ModuleType("win32com")
            pkg.client = win32_client

            with mock.patch.dict(
                sys.modules, {"pythoncom": pycom, "win32com": pkg, "win32com.client": win32_client}
            ):
                snap = read_vba_project_com(word_as_xlsm)

            self.assertEqual(seen_prog_ids, ["Word.Application"])
            self.assertEqual(snap.host_app, "word")
            self.assertEqual(counts["init"], counts["uninit"])

    def test_excel_active_doc_reused_without_closing(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            xlsm = os.path.join(tmp, "book.xlsm")
            with open(xlsm, "wb") as f:
                f.write(b"x")

            pycom, counts = self._mock_pycom()
            closed = {"doc": False, "app": False}
            src1 = "Public Sub MacroA(control As IRibbonControl)\nEnd Sub\n"
            src2 = "Sub MacroA()\nEnd Sub\nSub UniqueRun()\nEnd Sub\n"

            wb = types.SimpleNamespace(
                FullName=xlsm,
                Close=lambda **kw: closed.__setitem__("doc", True),
                VBProject=types.SimpleNamespace(
                    Protection=0,
                    VBComponents=_make_fake_vb_components(
                        [("modOne", 1, src1), ("modTwo", 1, src2), ("ThisWorkbook", 100, "")]
                    ),
                ),
            )
            excel_app = types.SimpleNamespace(
                Workbooks=[wb],
                Quit=lambda: closed.__setitem__("app", True),
            )
            win32_client = types.SimpleNamespace(
                GetActiveObject=lambda prog_id: excel_app,
                DispatchEx=lambda prog_id: (_ for _ in ()).throw(
                    AssertionError("Must reuse active workbook")
                ),
            )
            win32_pkg = types.ModuleType("win32com")
            win32_pkg.client = win32_client

            with mock.patch.dict(
                sys.modules,
                {"pythoncom": pycom, "win32com": win32_pkg, "win32com.client": win32_client},
            ):
                snap = read_vba_project_com(xlsm)

            self.assertTrue(snap.opened_from_active)
            self.assertEqual(snap.host_app, "excel")
            self.assertEqual(snap.duplicate_procedure_names, {"macroa"})
            self.assertFalse(closed["doc"])
            self.assertFalse(closed["app"])
            self.assertEqual(counts["init"], counts["uninit"])

    def test_powerpoint_dispatchex_avoids_visible_and_cleans_up(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            pptm = os.path.join(tmp, "deck.pptm")
            with open(pptm, "wb") as f:
                f.write(b"x")

            pycom, counts = self._mock_pycom()
            flags = {"closed": False, "quit": False, "with_window": None}

            class Presentations:
                def Open(self, path, ReadOnly=True, Untitled=False, WithWindow=False):
                    flags["with_window"] = WithWindow
                    return types.SimpleNamespace(
                        Close=lambda: flags.__setitem__("closed", True),
                        VBProject=types.SimpleNamespace(
                            Protection=0,
                            VBComponents=_make_fake_vb_components(
                                [("modPpt", 1, "Sub NextSlide(control As IRibbonControl)\nEnd Sub\n")]
                            ),
                        ),
                    )

            presentations_mgr = Presentations()

            class PptApp:
                AutomationSecurity = 0
                DisplayAlerts = 0
                Presentations = presentations_mgr

                def __setattr__(self, key, val):
                    if key == "Visible":
                        raise AssertionError("PowerPoint forbids setting Visible=False")
                    super().__setattr__(key, val)

                def Quit(self):
                    flags["quit"] = True

            win32_client = types.SimpleNamespace(
                GetActiveObject=lambda prog_id: (_ for _ in ()).throw(RuntimeError("No instance")),
                DispatchEx=lambda prog_id: PptApp(),
            )
            win32_pkg = types.ModuleType("win32com")
            win32_pkg.client = win32_client

            with mock.patch.dict(
                sys.modules,
                {"pythoncom": pycom, "win32com": win32_pkg, "win32com.client": win32_client},
            ):
                snap = read_vba_project_com(pptm)

            self.assertEqual(snap.host_app, "powerpoint")
            self.assertFalse(snap.opened_from_active)
            self.assertFalse(flags["with_window"])
            self.assertTrue(flags["closed"])
            self.assertTrue(flags["quit"])
            self.assertEqual(counts["init"], counts["uninit"])

    def test_word_trust_error_and_locked_project_always_cleanup(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            docm = os.path.join(tmp, "doc.docm")
            xlsm = os.path.join(tmp, "locked.xlsm")
            for p in (docm, xlsm):
                with open(p, "wb") as f:
                    f.write(b"x")

            pycom, counts = self._mock_pycom()

            # 1. Word Trust Center block
            word_closed = {"doc": False, "app": False}

            class BlockedDoc:
                @property
                def VBProject(self):
                    raise RuntimeError(
                        "(-2146827284, 'Programmatic access to Visual Basic Project is not trusted')"
                    )

                def Close(self, SaveChanges=0):
                    word_closed["doc"] = True

            word_app = types.SimpleNamespace(
                Visible=True,
                AutomationSecurity=0,
                DisplayAlerts=0,
                Documents=types.SimpleNamespace(Open=lambda **kw: BlockedDoc()),
                Quit=lambda: word_closed.__setitem__("app", True),
            )
            win32_word = types.SimpleNamespace(
                GetActiveObject=lambda p: (_ for _ in ()).throw(RuntimeError()),
                DispatchEx=lambda p: word_app,
            )
            pkg = types.ModuleType("win32com")
            pkg.client = win32_word

            with mock.patch.dict(
                sys.modules, {"pythoncom": pycom, "win32com": pkg, "win32com.client": win32_word}
            ):
                with self.assertRaises(VbaTrustAccessError):
                    read_vba_project_com(docm)
            self.assertTrue(word_closed["doc"] and word_closed["app"])

            # 2. Password protected VBAProject
            xl_closed = {"doc": False, "app": False}
            locked_doc = types.SimpleNamespace(
                VBProject=types.SimpleNamespace(Protection=1),
                Close=lambda SaveChanges=False: xl_closed.__setitem__("doc", True),
            )
            xl_app = types.SimpleNamespace(
                Visible=True,
                DisplayAlerts=True,
                EnableEvents=True,
                AutomationSecurity=0,
                Workbooks=types.SimpleNamespace(Open=lambda *a, **kw: locked_doc),
                Quit=lambda: xl_closed.__setitem__("app", True),
            )
            win32_xl = types.SimpleNamespace(
                GetActiveObject=lambda p: (_ for _ in ()).throw(RuntimeError()),
                DispatchEx=lambda p: xl_app,
            )
            pkg.client = win32_xl

            with mock.patch.dict(
                sys.modules, {"pythoncom": pycom, "win32com": pkg, "win32com.client": win32_xl}
            ):
                with self.assertRaises(VbaProtectedError):
                    read_vba_project_com(xlsm)
            self.assertTrue(xl_closed["doc"] and xl_closed["app"])
            self.assertEqual(counts["init"], 2)
            self.assertEqual(counts["uninit"], 2)

            # 3. Missing pywin32 library
            with mock.patch.dict(sys.modules, {"pythoncom": None, "win32com.client": None}):
                with self.assertRaises(VbaComError):
                    read_vba_project_com(xlsm)

    def test_update_vba_procedure_signature_com_single_multiline_and_errors(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            xlsm = os.path.join(tmp, "update_target.xlsm")
            with open(xlsm, "wb") as f:
                f.write(b"x")

            class EditableCodeModule:
                def __init__(self, initial_src: str):
                    self.lines = initial_src.splitlines()

                @property
                def CountOfLines(self) -> int:
                    return len(self.lines)

                def Lines(self, start: int, count: int) -> str:
                    return "\n".join(self.lines[start - 1 : start - 1 + count])

                def ReplaceLine(self, line_no: int, text: str) -> None:
                    self.lines[line_no - 1] = text

                def DeleteLines(self, start: int, count: int) -> None:
                    del self.lines[start - 1 : start - 1 + count]

                def InsertLines(self, line_no: int, text: str) -> None:
                    for offset, line in enumerate(text.splitlines()):
                        self.lines.insert(line_no - 1 + offset, line)

            work = os.path.join(tmp, ".~erd_update_target.xlsm")
            with open(work, "wb") as f:
                f.write(b"x")

            class FakeComps:
                def __init__(self, items):
                    self._items = items

                @property
                def Count(self):
                    return len(self._items)

                def Item(self, idx):
                    return self._items[idx - 1]

            def make_hidden(module_src: str, module_name: str, read_only: bool = False):
                mod = EditableCodeModule(module_src)
                comps = [types.SimpleNamespace(Name=module_name, Type=1, CodeModule=mod)]
                flags = {"saved": False, "closed": False, "quit": False, "open_path": None}
                doc = types.SimpleNamespace(
                    ReadOnly=read_only,
                    Save=lambda: flags.__setitem__("saved", True),
                    Close=lambda SaveChanges=False: flags.__setitem__("closed", True),
                    VBProject=types.SimpleNamespace(Protection=0, VBComponents=FakeComps(comps)),
                )

                class HiddenWorkbooks:
                    def Open(self, path, UpdateLinks=0, ReadOnly=True):
                        flags["open_path"] = path
                        flags["read_only_arg"] = ReadOnly
                        return doc

                app = types.SimpleNamespace(
                    Visible=True,
                    DisplayAlerts=True,
                    EnableEvents=True,
                    AutomationSecurity=0,
                    Workbooks=HiddenWorkbooks(),
                    Quit=lambda: flags.__setitem__("quit", True),
                )
                return mod, app, flags

            pycom, counts = self._mock_pycom()
            pkg = types.ModuleType("win32com")

            def run_update(path, app, **kwargs):
                # The user's live Office session must never be touched by a VBA edit.
                win32 = types.SimpleNamespace(
                    GetActiveObject=lambda p: (_ for _ in ()).throw(AssertionError("No active use")),
                    DispatchEx=lambda p: app,
                )
                pkg.client = win32
                with mock.patch.dict(
                    sys.modules, {"pythoncom": pycom, "win32com": pkg, "win32com.client": win32}
                ):
                    return update_vba_procedure_signature_com(path, **kwargs)

            # 0. Anything that is not a studio working copy (e.g. the original) is refused
            with self.assertRaises(ValueError):
                update_vba_procedure_signature_com(
                    xlsm, module_name="modMain", procedure_name="QuickRun"
                )

            # 1. Single-line ReplaceLine edits the working copy IN PLACE in a hidden instance
            mod1, hidden_app, hidden_flags = make_hidden(
                "Option Explicit\n\nSub QuickRun()\n    MsgBox 1\nEnd Sub\n", "modMain"
            )
            res = run_update(
                work, hidden_app, module_name="modMain", procedure_name="QuickRun", control_type="button"
            )
            self.assertIsInstance(res, VbaSignatureUpdateResult)
            self.assertEqual(os.path.normcase(hidden_flags["open_path"]), os.path.normcase(work))
            self.assertFalse(hidden_flags["read_only_arg"])
            self.assertTrue(hidden_flags["saved"] and hidden_flags["closed"] and hidden_flags["quit"])
            self.assertTrue(res.saved_to_disk)
            self.assertEqual(os.path.normcase(res.snapshot.file_path), os.path.normcase(work))
            self.assertEqual(mod1.lines[2], "Public Sub QuickRun(Optional control As IRibbonControl)")
            self.assertTrue(res.snapshot.all_procedures[0].is_ribbon_callback)
            with open(xlsm, "rb") as f:
                self.assertEqual(f.read(), b"x")

            # 2. Multiline DeleteLines + InsertLines
            mod2, hidden_app2, hidden_flags2 = make_hidden(
                "Private Sub MultiJob( _\n    ByVal mode As Integer)\n    Debug.Print mode\nEnd Sub\n",
                "modRibbon",
            )
            run_update(
                work, hidden_app2, module_name="modRibbon", procedure_name="MultiJob", control_type="checkBox"
            )
            self.assertTrue(hidden_flags2["saved"] and hidden_flags2["closed"])
            self.assertEqual(
                mod2.lines[0], "Public Sub MultiJob(control As IRibbonControl, pressed As Boolean)"
            )
            self.assertEqual(mod2.lines[1], "    Debug.Print mode")

            # 3. Read-Only working copy rejects edit cleanly and still closes Office
            _mod, ro_app, ro_flags = make_hidden("Sub QuickRun()\nEnd Sub\n", "modMain", read_only=True)
            with self.assertRaises(VbaComError):
                run_update(work, ro_app, module_name="modMain", procedure_name="QuickRun")
            self.assertTrue(ro_flags["closed"] and ro_flags["quit"])
            self.assertFalse(ro_flags["saved"])
            self.assertEqual(counts["init"], counts["uninit"])


if __name__ == "__main__":
    unittest.main()
