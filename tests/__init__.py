"""Test suite package for Office Ribbon Studio modular architecture."""

import atexit
from contextlib import contextmanager
import os
from pathlib import Path
import sys
import tempfile
from unittest import mock

PROJECT_ROOT = str(Path(__file__).resolve().parent.parent)
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from ribbon_studio import config as _config  # noqa: E402
from ribbon_studio.core import work_copy as _work_copy  # noqa: E402
from ribbon_studio.models import RibbonNode  # noqa: E402 (needs PROJECT_ROOT on sys.path)

# Isolate test runs from the user's real %LOCALAPPDATA%/OfficeRibbonStudio data
_TEST_APPDATA = tempfile.TemporaryDirectory(prefix="erd_test_appdata_")
atexit.register(_TEST_APPDATA.cleanup)
_config._SETTINGS_PATH_OVERRIDE = os.path.join(_TEST_APPDATA.name, "settings.json")
_work_copy._BACKUP_DIR_OVERRIDE = os.path.join(_TEST_APPDATA.name, "backups")
_work_copy._STAGING_DIR_OVERRIDE = os.path.join(_TEST_APPDATA.name, "staging")


def create_default_ribbon_model() -> RibbonNode:
    """Starter design used as a fixture: 1 tab, 1 group, button + separator + dropDown + editBox."""
    root = RibbonNode("root", "customUI")
    tab = RibbonNode("tab", "customTab_1", "MY TOOLS")
    root.add_child(tab)

    grp1 = RibbonNode("group", "customGroup_1", "Data Operations")
    tab.add_child(grp1)

    btn1 = RibbonNode("button", "btn_RunProcess", "Run Process")
    btn1.attributes = {
        "onAction": "Macro_RunProcess",
        "imageMso": "HappyFace",
        "size": "large",
        "showLabel": "true",
        "showImage": "true",
        "supertip": "Execute automated data processing routine",
    }
    grp1.add_child(btn1)

    sep = RibbonNode("separator", "sep_1")
    grp1.add_child(sep)

    dd = RibbonNode("dropDown", "dd_FilterRegion", "Select Region")
    dd.attributes = {"onAction": "Macro_SelectRegion", "sizeString": "WWWWWWWW"}
    dd.add_child(RibbonNode("item", "it_North", "North Region"))
    dd.add_child(RibbonNode("item", "it_South", "South Region"))
    grp1.add_child(dd)

    eb = RibbonNode("editBox", "eb_FiscalYear", "Fiscal Year")
    eb.attributes = {
        "onChange": "Macro_ChangeFiscalYear",
        "sizeString": "WWWW",
        "supertip": "Enter 4-digit year",
    }
    grp1.add_child(eb)

    return root


@contextmanager
def answer_add_dialogs(*answers):
    """
    Answer each Add dialog in turn. An answer is a label (the ID is derived from it exactly as
    the dialog does) or a dict with `label` and optional `tab` (built-in tab idMso) and
    `position` (e.g. ("insertAfterMso", "GroupFont")). Fails if an answer is left unused.
    """
    from ribbon_studio.models import derive_node_id
    from ribbon_studio.ui.dialogs import NewNodeAnswer

    pending = list(answers)

    def fake(_parent, _title, node_type, used_ids, positions=None, builtin_tabs=None):
        answer = pending.pop(0)
        if isinstance(answer, str):
            answer = {"label": answer}
        tab = answer.get("tab", builtin_tabs[0][0] if builtin_tabs else "")
        return NewNodeAnswer(
            answer["label"],
            derive_node_id(node_type, answer["label"], used_ids),
            answer.get("position"),
            tab,
        )

    with mock.patch("ribbon_studio.ui.main_window.prompt_label_id_dialog", side_effect=fake) as spy:
        yield spy
    assert not pending, f"Add dialogs not shown for: {pending}"


def load_starter_design(studio) -> None:
    """The studio starts empty; tests written around the starter design load it explicitly."""
    studio.ribbon_model = create_default_ribbon_model()
    studio.refresh_tree_view()
    studio.sync_model_to_code()


def status_line(studio) -> str:
    """The one-line status message."""
    return str(studio.lbl_status.cget("text"))


def status_color(studio) -> str:
    """Foreground color of the status message."""
    return str(studio.lbl_status.cget("fg"))


def doc_state(studio) -> str:
    """Saved / Unsaved status derived from the file row's document tooltip ('' before first edit/save)."""
    tip = studio._get_document_status_tooltip()
    if not tip:
        return ""
    if "Status: Unsaved" in tip:
        return "Unsaved"
    if "Status: Saved (all changes saved at" in tip:
        return "Saved"
    return ""


# Hand-written RibbonX documents (custom tab, dropDown/editBox, built-in idMso tab, <commands>)
# that exercise the XML -> Visual Tree path ('Sync to Visual').
ROUNDTRIP_XML = {
    "Excel: Custom Tab with Groups & Buttons": """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
    <ribbon>
        <tabs>
            <tab id="customTab_Excel" label="QUICK TOOLS">
                <group id="grp_Export" label="Export Data">
                    <button id="btn_ExportPDF" label="Export to PDF" imageMso="FileSaveAsPdfOrXps" size="large" onAction="Macro_ExportPDF" supertip="Convert workbook sheets to PDF format"/>
                    <separator id="sep_1"/>
                    <button id="btn_Print" label="Quick Print" imageMso="FilePrintQuick" size="normal" onAction="Macro_QuickPrint"/>
                    <button id="btn_SendMail" label="Send Email" imageMso="FileSendAsAttachment" size="normal" onAction="Macro_SendEmail"/>
                </group>
                <group id="grp_Format" label="Formatting">
                    <button id="btn_CleanData" label="Clean Data" imageMso="TableClear" size="large" onAction="Macro_CleanData"/>
                </group>
            </tab>
        </tabs>
    </ribbon>
</customUI>""",

    "Dropdown Lists & EditBoxes (Data Inputs)": """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
    <ribbon>
        <tabs>
            <tab id="customTab_Inputs" label="DATA CONTROLS">
                <group id="grp_Filters" label="Interactive Filters">
                    <dropDown id="dd_Branch" label="Select Region:" imageMso="OrganizationChart" onAction="Macro_SelectRegion" sizeString="WWWWWWWW">
                        <item id="it_NY" label="New York Head Office"/>
                        <item id="it_LDN" label="London Regional Branch"/>
                        <item id="it_SG" label="Singapore APAC Branch"/>
                    </dropDown>
                    <separator id="sep_input"/>
                    <editBox id="eb_FilterYear" label="Fiscal Year:" imageMso="Calendar" onChange="Macro_ChangeYear" sizeString="WWWW" supertip="Enter 4-digit fiscal year (e.g. 2026)"/>
                </group>
            </tab>
        </tabs>
    </ribbon>
</customUI>""",

    "Attach Group to Built-in Tab (Home Tab)": """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
    <ribbon>
        <tabs>
            <!-- Injects a custom group directly into standard Microsoft Office Home Tab -->
            <tab idMso="TabHome">
                <group id="grp_MyHomeTools" label="My Automation Tools">
                    <button id="btn_QuickReport" label="Generate Report" imageMso="FileSave" size="large" onAction="Macro_RunReport" supertip="Generate instant balance summary"/>
                    <separator id="sep_home"/>
                    <button id="btn_SyncCloud" label="Sync to Cloud" imageMso="ServerConnection" size="normal" onAction="Macro_SyncCloud"/>
                </group>
            </tab>
        </tabs>
    </ribbon>
</customUI>""",

    "Repurpose Office Commands (Save/Print)": """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
    <!-- Intercept and repurpose standard Microsoft Office commands -->
    <commands>
        <command idMso="FileSave" onAction="MyCustomSaveRoutine"/>
        <command idMso="FilePrint" onAction="MyCustomPrintRoutine"/>
    </commands>
    <ribbon>
        <tabs>
            <tab id="customTab_Secured" label="SECURED ENVIRONMENT">
                <group id="grp_Secured" label="File Protection">
                    <button id="btn_Unlock" label="Unlock Controls" imageMso="Lock" size="large" onAction="Macro_UnlockSystem"/>
                </group>
            </tab>
        </tabs>
    </ribbon>
</customUI>""",
}
