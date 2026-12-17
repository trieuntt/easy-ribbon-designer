import os
import sys
import tempfile
import types
import unittest
from unittest import mock
import zipfile

from ribbon_studio.core.vba_com import (
    UnsupportedOfficeFormatError,
    VbaComError,
    VbaModuleInfo,
    VbaProcedureInfo,
    VbaProjectSnapshot,
    VbaProtectedError,
    VbaSyncOperation,
    VbaTrustAccessError,
    allowed_dynamic_attrs_for_node,
    allowed_events_for_node,
    analyze_all_callbacks,
    extract_all_callback_bindings,
    parse_vba_procedures,
    plan_vba_signature_update,
    read_vba_project_com,
    sync_vba_callbacks_com,
    update_vba_procedure_signature_com,
)
from ribbon_studio.models import RibbonNode
from ribbon_studio.ui import RibbonDesignerStudio
from ribbon_studio.ui.vba_workbench import VbaWorkbenchWindow, open_vba_workbench


def _make_dummy_xlsm(path: str) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
        zf.writestr("xl/workbook.xml", "<workbook/>")
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>",
        )


def _make_fake_vb_components(modules_spec: list[tuple[str, int, str]]):
    class FakeCodeMod:
        def __init__(self, initial: str = "") -> None:
            self.lines = initial.splitlines()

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
            for offset, ln in enumerate(text.splitlines()):
                self.lines.insert(line_no - 1 + offset, ln)

        def AddFromString(self, text: str) -> None:
            self.lines.extend(text.replace("\r\n", "\n").splitlines())

    class FakeComp:
        def __init__(self, name: str, mtype: int, src: str = "") -> None:
            self.Name = name
            self.Type = mtype
            self.CodeModule = FakeCodeMod(src)

    class FakeComps:
        def __init__(self, specs: list[tuple[str, int, str]]) -> None:
            self._items = [FakeComp(n, t, s) for n, t, s in specs]

        @property
        def Count(self) -> int:
            return len(self._items)

        def Item(self, idx: int):
            return self._items[idx - 1]

        def Add(self, comp_type: int):
            comp = FakeComp(f"Module{len(self._items) + 1}", comp_type, "")
            self._items.append(comp)
            return comp

    return FakeComps(modules_spec)


def _mock_pycom():
    counts = {"init": 0, "uninit": 0}
    pycom = types.SimpleNamespace(
        CoInitialize=lambda: counts.__setitem__("init", counts["init"] + 1),
        CoUninitialize=lambda: counts.__setitem__("uninit", counts["uninit"] + 1),
    )
    return pycom, counts


class TestVbaParserAndPlanner(unittest.TestCase):
    def test_parses_multiline_signatures_skips_api_and_comments(self) -> None:
        source = '''
Option Explicit
Public Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Rem Sub IgnoredRemSub()
' Sub IgnoredApostropheSub()

Public Sub OnExportData( _
    ByVal control As IRibbonControl)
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
        self.assertTrue(p0.is_standard_module and p0.is_ribbon_callback and p0.is_assignable)
        self.assertEqual(p1.visibility, "Public")
        self.assertTrue(p2.is_assignable)
        self.assertEqual(p3.kind, "Function")
        self.assertFalse(p3.is_assignable)
        self.assertIn("(2 + 3)", p3.params)

        dups = {"quickrefresh"}
        self.assertEqual(p0.assignment_name(dups), "OnExportData")
        self.assertEqual(p1.assignment_name(dups), "modRibbon.QuickRefresh")
        self.assertEqual(p0.assignment_name(dups, force_module_prefix=True), "modRibbon.OnExportData")

    def test_plan_vba_signature_update_all_types_and_guards(self) -> None:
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
        self.assertEqual(
            p_btn.new_declaration, "Public Sub QuickRefresh(Optional control As IRibbonControl)"
        )
        self.assertFalse(p_btn.has_custom_params_warning)

        p_chk = plan_vba_signature_update(procs["QuickRefresh"], "checkBox", source)
        self.assertEqual(
            p_chk.new_declaration, "Public Sub QuickRefresh(control As IRibbonControl, pressed As Boolean)"
        )

        p_cbo = plan_vba_signature_update(procs["QuickRefresh"], "comboBox", source, callback_attr="onChange")
        self.assertEqual(
            p_cbo.new_declaration, "Public Sub QuickRefresh(control As IRibbonControl, text As String)"
        )

        p_dd = plan_vba_signature_update(procs["QuickRefresh"], "dropDown", source)
        self.assertEqual(
            p_dd.new_declaration,
            "Public Sub QuickRefresh(control As IRibbonControl, id As String, index As Integer)",
        )

        p_onload = plan_vba_signature_update(
            procs["QuickRefresh"], "customUI", source, callback_attr="onLoad"
        )
        self.assertEqual(p_onload.new_declaration, "Public Sub QuickRefresh(ribbon As IRibbonUI)")

        p_dyn = plan_vba_signature_update(
            procs["QuickRefresh"], "button", source, callback_attr="getEnabled"
        )
        self.assertEqual(
            p_dyn.new_declaration, "Public Sub QuickRefresh(control As IRibbonControl, ByRef returnedVal)"
        )

        p_ind = plan_vba_signature_update(procs["IndentedTask"], "button", source)
        self.assertEqual(
            p_ind.new_declaration,
            "    Public Sub IndentedTask(Optional control As IRibbonControl) ' keep note",
        )

        p_priv = plan_vba_signature_update(procs["StealthCallback"], "button", source)
        self.assertTrue(p_priv.can_update and p_priv.visibility_changed)
        self.assertEqual(
            p_priv.new_declaration, "Public Sub StealthCallback(ByVal control As IRibbonControl)"
        )

        p_multi = plan_vba_signature_update(procs["MultiArgSub"], "button", source)
        self.assertTrue(p_multi.has_custom_params_warning)
        self.assertEqual(p_multi.decl_end_line - p_multi.start_line, 1)

        p_ready = plan_vba_signature_update(procs["ReadyButton"], "button", source)
        self.assertTrue(p_ready.already_compatible)

        p_fn = plan_vba_signature_update(procs["ComputeTotal"], "button", source)
        self.assertFalse(p_fn.can_update)

    def test_analyze_all_callbacks_detects_ready_mismatch_missing_and_conflicts(self) -> None:
        root = RibbonNode("root", "customUI")
        root.attributes["onLoad"] = "Ribbon_OnLoad"
        tab = RibbonNode("tab", "tab_1", "Home")
        grp = RibbonNode("group", "grp_1", "Tools")
        btn = RibbonNode("button", "btn_1", "Run")
        btn.attributes.update({"onAction": "SharedMacro", "getEnabled": "CheckEnabled"})
        chk = RibbonNode("checkBox", "chk_1", "Auto")
        chk.attributes["onAction"] = "SharedMacro"
        eb = RibbonNode("editBox", "eb_1", "Query")
        eb.attributes["onChange"] = "MissingTextSub"
        root.add_child(tab)
        tab.add_child(grp)
        grp.add_child(btn)
        grp.add_child(chk)
        grp.add_child(eb)

        src = (
            "Public Sub Ribbon_OnLoad(ribbon As IRibbonUI)\nEnd Sub\n"
            "Public Sub SharedMacro(control As IRibbonControl)\nEnd Sub\n"
            "Sub CheckEnabled()\nEnd Sub\n"
        )
        snap = VbaProjectSnapshot(
            file_path="C:\\temp\\test.xlsm",
            host_app="excel",
            modules=[
                VbaModuleInfo(
                    name="modMain",
                    module_type=1,
                    source_code=src,
                    procedures=parse_vba_procedures(src, "modMain", 1),
                )
            ],
        )

        bindings = extract_all_callback_bindings(root, include_unassigned=True)
        items = analyze_all_callbacks(bindings, snap)
        by_key = {(it.binding.node.node_id, it.binding.attr_name): it for it in items}

        self.assertEqual(by_key[("customUI", "onLoad")].status, "ready")
        self.assertEqual(by_key[("btn_1", "getEnabled")].status, "sig_mismatch")
        self.assertEqual(by_key[("eb_1", "onChange")].status, "missing")
        self.assertTrue(by_key[("btn_1", "onAction")].conflict_note)
        self.assertEqual(by_key[("btn_1", "onAction")].status, "sig_mismatch")


class TestVbaComDirectExecution(unittest.TestCase):
    def test_rejects_macro_free_xlsx_and_open_office_doc(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            xlsx = os.path.join(tmp, "plain.xlsx")
            with open(xlsx, "wb") as fh:
                fh.write(b"not-a-macro-workbook")
            with self.assertRaises(UnsupportedOfficeFormatError):
                read_vba_project_com(xlsx)

            xlsm = os.path.join(tmp, "book.xlsm")
            _make_dummy_xlsm(xlsm)

            pycom, counts = _mock_pycom()
            active_doc = types.SimpleNamespace(FullName=os.path.abspath(xlsm))
            active_app = types.SimpleNamespace(Workbooks=[active_doc])
            win32 = types.SimpleNamespace(
                GetActiveObject=lambda _prog: active_app,
                DispatchEx=lambda _prog: None,
            )
            pkg = types.ModuleType("win32com")
            pkg.client = win32
            with mock.patch.dict(
                sys.modules, {"pythoncom": pycom, "win32com": pkg, "win32com.client": win32}
            ):
                with self.assertRaises(VbaComError) as ctx:
                    update_vba_procedure_signature_com(xlsm, "modMain", "RunReport", "button")
                self.assertIn("currently open", str(ctx.exception))
            self.assertEqual(counts["init"], counts["uninit"])

    def test_translates_trust_access_and_locked_project_errors(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            xlsm = os.path.join(tmp, "locked.xlsm")
            _make_dummy_xlsm(xlsm)

            pycom, counts = _mock_pycom()

            class FakeDocTrust:
                @property
                def VBProject(self):
                    raise RuntimeError(
                        "(-2146827284, 'Programmatic access to Visual Basic Project is not trusted', None, None)"
                    )

                def Close(self, SaveChanges=False):
                    pass

            class FakeDocLocked:
                VBProject = types.SimpleNamespace(Protection=1)

                def Close(self, SaveChanges=False):
                    pass

            for fake_doc, exc_cls in (
                (FakeDocTrust(), VbaTrustAccessError),
                (FakeDocLocked(), VbaProtectedError),
            ):
                app = types.SimpleNamespace(
                    Visible=True,
                    DisplayAlerts=True,
                    EnableEvents=True,
                    AutomationSecurity=0,
                    Workbooks=types.SimpleNamespace(Open=lambda *a, **kw: fake_doc),
                    Quit=lambda: None,
                )
                win32 = types.SimpleNamespace(
                    GetActiveObject=lambda _p: (_ for _ in ()).throw(RuntimeError("not running")),
                    DispatchEx=lambda _p: app,
                )
                pkg = types.ModuleType("win32com")
                pkg.client = win32
                with mock.patch.dict(
                    sys.modules, {"pythoncom": pycom, "win32com": pkg, "win32com.client": win32}
                ):
                    with self.assertRaises(exc_cls):
                        read_vba_project_com(xlsm)
            self.assertEqual(counts["init"], counts["uninit"])

    def test_direct_update_and_batch_sync_save_to_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            xlsm = os.path.join(tmp, "direct.xlsm")
            _make_dummy_xlsm(xlsm)

            src_mod = (
                "Option Explicit\n"
                "Public gRibbon As IRibbonUI\n"
                "Sub Ribbon_OnLoad()\n"
                "End Sub\n"
                "Private Sub MultiLineBtn( _\n"
                "    ByVal oldArg As Long)\n"
                "End Sub\n"
            )
            comps = _make_fake_vb_components([("modMain", 1, src_mod)])
            flags = {"saved": 0, "closed": 0, "quit": 0}
            doc = types.SimpleNamespace(
                ReadOnly=False,
                Save=lambda: flags.__setitem__("saved", flags["saved"] + 1),
                Close=lambda SaveChanges=False: flags.__setitem__("closed", flags["closed"] + 1),
                VBProject=types.SimpleNamespace(Protection=0, VBComponents=comps),
            )
            app = types.SimpleNamespace(
                Visible=True,
                DisplayAlerts=True,
                EnableEvents=True,
                AutomationSecurity=0,
                Workbooks=types.SimpleNamespace(Open=lambda *a, **kw: doc),
                Quit=lambda: flags.__setitem__("quit", flags["quit"] + 1),
            )
            pycom, counts = _mock_pycom()
            win32 = types.SimpleNamespace(
                GetActiveObject=lambda _p: (_ for _ in ()).throw(RuntimeError("not running")),
                DispatchEx=lambda _p: app,
            )
            pkg = types.ModuleType("win32com")
            pkg.client = win32

            with mock.patch.dict(
                sys.modules, {"pythoncom": pycom, "win32com": pkg, "win32com.client": win32}
            ):
                res_upd = update_vba_procedure_signature_com(
                    xlsm, "modMain", "MultiLineBtn", control_type="button"
                )
                self.assertTrue(res_upd.saved_to_disk)
                self.assertEqual(
                    res_upd.new_declaration,
                    "Public Sub MultiLineBtn(control As IRibbonControl)",
                )

                ops = [
                    VbaSyncOperation("update_signature", "modMain", "Ribbon_OnLoad", "onLoad", "customUI"),
                    VbaSyncOperation(
                        "insert_sub", "modRibbonCallbacks", "ToggleAuto", "onAction", "checkBox", "Auto"
                    ),
                    VbaSyncOperation(
                        "insert_sub", "modRibbonCallbacks", "ToggleAuto", "onAction", "checkBox", "Auto"
                    ),
                ]
                res_batch = sync_vba_callbacks_com(xlsm, ops)

            self.assertEqual(flags["saved"], 2)
            self.assertEqual(flags["closed"], 2)
            self.assertEqual(flags["quit"], 2)
            self.assertEqual(counts["init"], counts["uninit"])
            self.assertEqual(res_batch.updated, ("modMain.Ribbon_OnLoad",))
            self.assertEqual(res_batch.inserted, ("modRibbonCallbacks.ToggleAuto",))
            self.assertEqual(res_batch.created_modules, ("modRibbonCallbacks",))
            self.assertEqual(len(res_batch.skipped), 1)
            self.assertIn("Option Explicit", res_batch.snapshot.modules[1].source_code)
            self.assertIn("pressed As Boolean", res_batch.snapshot.modules[1].source_code)


class TestVbaWorkbenchGui(unittest.TestCase):
    def setUp(self) -> None:
        self.app = RibbonDesignerStudio()
        self.app.withdraw()
        self.app.update_idletasks()

    def tearDown(self) -> None:
        try:
            self.app.destroy()
        except Exception:
            pass

    def test_workbench_two_way_link_add_callback_and_direct_update(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            xlsm = os.path.join(tmp, "wb.xlsm")
            _make_dummy_xlsm(xlsm)
            self.assertTrue(self.app.load_office_file(xlsm))
            self.app.on_apply_template("basic_medium")
            btn = self.app.ribbon_model.children[0].children[0].children[0]
            self.app.selected_node = btn

            wb = open_vba_workbench(self.app)
            self.assertIsInstance(wb, VbaWorkbenchWindow)
            # Re-opening lifts the existing singleton window
            self.assertIs(open_vba_workbench(self.app), wb)

            src = "Sub OnNewAction()\nEnd Sub\nPublic Sub ExistingBtn(control As IRibbonControl)\nEnd Sub\n"
            snap = VbaProjectSnapshot(
                file_path=xlsm,
                host_app="excel",
                modules=[
                    VbaModuleInfo(
                        name="modMain",
                        module_type=1,
                        source_code=src,
                        procedures=parse_vba_procedures(src, "modMain", 1),
                    )
                ],
            )
            wb._apply_scanned_snapshot(snap)
            self.assertIn("ExistingBtn", wb.cmb_macro["values"])

            # 1. Control-first selection opens on `btn` with ALL schema-valid events in Event dropdown
            self.assertIs(wb._selected_node, btn)
            self.assertEqual(wb._selected_event, "onAction")
            event_values = wb.cmb_event["values"]
            self.assertTrue(any(v.startswith("onAction ") for v in event_values))
            self.assertTrue(any(v.startswith("getEnabled ") for v in event_values))
            self.assertTrue(any(v.startswith("getVisible ") for v in event_values))
            self.assertTrue(any(v.startswith("getLabel ") for v in event_values))
            self.assertEqual(
                allowed_events_for_node(btn),
                ("onAction", "getEnabled", "getVisible", "getLabel", "getImage", "getSupertip"),
            )

            # 2. Switch Event to `getEnabled`, assign VBA Sub, and click Apply
            ge_disp = wb._attr_to_event_display["getEnabled"]
            wb.event_var.set(ge_disp)
            wb._on_event_selected()
            self.assertEqual(wb._selected_event, "getEnabled")
            self.assertIn("ByRef returnedVal", wb.lbl_detail_sig.cget("text"))

            wb.macro_var.set("CheckBtnEnabled")
            wb.on_apply_event_macro()
            self.assertEqual(btn.attributes.get("getEnabled"), "CheckBtnEnabled")
            self.assertEqual(wb._selected_item.status, "missing")

            # 3. Clicking `onAction` child row switches Event back to `onAction`, link OnNewAction -> sig_mismatch
            on_act_disp = wb._attr_to_event_display["onAction"]
            wb.event_var.set(on_act_disp)
            wb._on_event_selected()
            wb.macro_var.set("OnNewAction")
            wb.on_apply_event_macro()
            self.assertEqual(btn.attributes.get("onAction"), "OnNewAction")
            self.assertEqual(wb._selected_item.status, "sig_mismatch")
            preview_text = wb.txt_preview.get("1.0", "end-1c")
            self.assertIn("- Sub OnNewAction()", preview_text)
            self.assertIn("+ Public Sub OnNewAction(Optional control As IRibbonControl)", preview_text)

            # 4. Direct update via Workbench creates .bak and refreshes status to ready
            fixed_src = (
                "Public Sub OnNewAction(Optional control As IRibbonControl)\nEnd Sub\n"
                "Public Sub ExistingBtn(control As IRibbonControl)\nEnd Sub\n"
            )
            fixed_snap = VbaProjectSnapshot(
                file_path=xlsm,
                host_app="excel",
                modules=[
                    VbaModuleInfo(
                        name="modMain",
                        module_type=1,
                        source_code=fixed_src,
                        procedures=parse_vba_procedures(fixed_src, "modMain", 1),
                    )
                ],
            )
            with mock.patch(
                "ribbon_studio.ui.vba_workbench.update_vba_procedure_signature_com",
                return_value=mock.Mock(
                    snapshot=fixed_snap,
                    module_name="modMain",
                    procedure_name="OnNewAction",
                    saved_to_disk=True,
                ),
            ), mock.patch.object(wb, "_run_com_task", side_effect=lambda _m, fn, cb: cb(fn())):
                wb.on_update_signature()

            self.assertTrue(os.path.isfile(f"{xlsm}.bak"))
            self.assertEqual(wb._selected_item.status, "ready")

            # Undo reverts the XML binding on the restored model
            self.app.on_undo()
            restored_btn = self.app.ribbon_model.children[0].children[0].children[0]
            self.assertEqual(restored_btn.attributes.get("onAction"), "OnRefreshData")

            # Centering & geometry check when shown
            self.app.deiconify()
            self.app.update()
            wb.update_idletasks()
            self.assertGreaterEqual(wb.winfo_width(), 760)
            self.assertGreaterEqual(wb.winfo_height(), 500)
            self.assertGreaterEqual(wb.btn_sync_all.winfo_reqheight(), 20)

            wb.on_close()
            self.assertIsNone(getattr(self.app, "_vba_workbench_dlg", None))

    def test_main_window_survives_when_optional_workbench_disabled(self) -> None:
        with mock.patch("ribbon_studio.ui.main_window._open_vba_workbench", None), mock.patch(
            "ribbon_studio.ui.main_window._refresh_vba_workbench", None
        ):
            studio = RibbonDesignerStudio()
            studio.withdraw()
            try:
                studio.on_open_vba_workbench()
            finally:
                studio.destroy()


if __name__ == "__main__":
    unittest.main()
