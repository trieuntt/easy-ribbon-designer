"""Test suite package for Easy Ribbon Designer (Tree-First Lite)."""

import atexit
import os
from pathlib import Path
import sys
import tempfile

PROJECT_ROOT = str(Path(__file__).resolve().parent.parent)
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from easy_ribbon_designer import config as _config  # noqa: E402
from easy_ribbon_designer.models import RibbonNode  # noqa: E402

# Isolate test runs from the user's real %LOCALAPPDATA%/EasyRibbonDesigner data
_TEST_APPDATA = tempfile.TemporaryDirectory(prefix="erd_test_appdata_")
atexit.register(_TEST_APPDATA.cleanup)
_config._SETTINGS_PATH_OVERRIDE = os.path.join(_TEST_APPDATA.name, "settings.json")


def create_default_ribbon_model() -> RibbonNode:
    """Starter fixture: 1 tab, 1 group, button + separator + dropDown + editBox."""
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


ROUNDTRIP_XML = {
    "Excel: Custom Tab with Groups & Buttons": """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
    <ribbon>
        <tabs>
            <tab id="customTab_Excel" label="QUICK TOOLS">
                <group id="grp_Export" label="Export Data">
                    <button id="btn_ExportPDF" label="Export to PDF" imageMso="FileSaveAsPdfOrXps" size="large" onAction="Macro_ExportPDF" supertip="Convert workbook sheets to PDF format"/>
                    <separator id="sep_1"/>
                    <button id="btn_Print" label="Quick Print" imageMso="FilePrintQuick" size="normal" onAction="Macro_QuickPrint"/>
                </group>
            </tab>
        </tabs>
    </ribbon>
</customUI>""",
    "Attach Group to Built-in Tab (Home Tab)": """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
    <ribbon>
        <tabs>
            <tab idMso="TabHome">
                <group id="grp_MyHomeTools" label="My Automation Tools">
                    <button id="btn_QuickReport" label="Generate Report" imageMso="FileSave" size="large" onAction="Macro_RunReport"/>
                </group>
            </tab>
        </tabs>
    </ribbon>
</customUI>""",
    "Repurpose Office Commands (Save/Print)": """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
    <commands>
        <command idMso="FileSave" onAction="MyCustomSaveRoutine"/>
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
