"""
Microsoft Office RibbonX constants, regex patterns, preset imageMso icon lists,
and built-in tab identifiers.
"""

import re

RE_ALPHANUMERIC = re.compile(r"[^a-zA-Z0-9_]")
RE_MACRO_VALID = re.compile(r"^[a-zA-Z][a-zA-Z0-9_.]*$")

# Default target is Office 2010-2024 / Microsoft 365 (customUI14.xml)
OFFICE_2010_NS = "http://schemas.microsoft.com/office/2009/07/customui"
OFFICE_2007_NS = "http://schemas.microsoft.com/office/2006/01/customui"
OFFICE_EXTENSIBILITY_REL_TYPE = (
    "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
)
OFFICE_IMAGE_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
)
CUSTOM_UI_14_PATH = "customUI/customUI14.xml"
CUSTOM_UI_07_PATH = "customUI/customUI.xml"

# Built-in tabs shared by Word / PowerPoint (their groups differ per app and are not listed).
COMMON_BUILTIN_TABS = [
    ("TabHome", "Home"),
    ("TabInsert", "Insert"),
    ("TabReview", "Review"),
    ("TabView", "View"),
    ("TabDeveloper", "Developer"),
    ("TabAddIns", "Add-ins"),
]

# Excel's default Ribbon (Live Preview + built-in tab / group pickers): (tab idMso, label,
# [(group idMso, label)], shown
# by default). Main groups only (Office Fluent UI command identifiers); an insertAfterMso /
# insertBeforeMso target missing here is reported and the item is placed at the end.
EXCEL_BUILTIN_RIBBON = [
    ("TabHome", "Home", [
        ("GroupClipboard", "Clipboard"),
        ("GroupFont", "Font"),
        ("GroupAlignmentExcel", "Alignment"),
        ("GroupNumber", "Number"),
        ("GroupStyles", "Styles"),
        ("GroupCells", "Cells"),
        ("GroupEditingExcel", "Editing"),
    ], True),
    ("TabInsert", "Insert", [
        ("GroupInsertTablesExcel", "Tables"),
        ("GroupInsertIllustrations", "Illustrations"),
        ("GroupInsertChartsExcel", "Charts"),
        ("GroupInsertLinks", "Links"),
        ("GroupInsertText", "Text"),
        ("GroupInsertSymbols", "Symbols"),
    ], True),
    ("TabPageLayoutExcel", "Page Layout", [
        ("GroupThemesExcel", "Themes"),
        ("GroupPageSetup", "Page Setup"),
        ("GroupPageLayoutScaleToFit", "Scale to Fit"),
        ("GroupPageLayoutSheetOptions", "Sheet Options"),
        ("GroupArrange", "Arrange"),
    ], True),
    ("TabFormulas", "Formulas", [
        ("GroupFunctionLibrary", "Function Library"),
        ("GroupNamedCells", "Defined Names"),
        ("GroupFormulaAuditing", "Formula Auditing"),
        ("GroupCalculation", "Calculation"),
    ], True),
    ("TabData", "Data", [
        ("GroupGetExternalData", "Get External Data"),
        ("GroupConnections", "Connections"),
        ("GroupSortFilter", "Sort & Filter"),
        ("GroupDataTools", "Data Tools"),
        ("GroupOutline", "Outline"),
    ], True),
    ("TabReview", "Review", [
        ("GroupProofing", "Proofing"),
        ("GroupComments", "Comments"),
    ], True),
    ("TabView", "View", [
        ("GroupWorkbookViews", "Workbook Views"),
        ("GroupViewShowHide", "Show"),
        ("GroupZoom", "Zoom"),
        ("GroupWindow", "Window"),
        ("GroupMacros", "Macros"),
    ], True),
    # Hidden until enabled in Excel Options (or visible="true" in the XML).
    ("TabDeveloper", "Developer", [
        ("GroupCode", "Code"),
        ("GroupControls", "Controls"),
        ("GroupXml", "XML"),
    ], False),
]

COMMON_ICONS = sorted([
    "FileSave", "FileSaveAs", "FileNew", "FileOpen", "FileClose", "FilePrint", "FileExit",
    "SaveAll", "DocumentLocation", "Properties",
    "Cut", "Copy", "Paste", "PasteSpecial", "FormatPainter", "Undo", "Redo", "SelectAll",
    "FindDialog", "ReplaceDialog", "GoTo", "Clear", "Delete",
    "Bold", "Italic", "Underline", "Strikethrough", "Subscript", "Superscript",
    "FontColor", "FontColorPicker", "FontDialog", "FontSizeIncrease", "FontSizeDecrease",
    "AlignLeft", "AlignCenter", "AlignRight", "AlignJustify", "IndentIncrease", "IndentDecrease",
    "Bullets", "Numbering", "BordersAll", "Shading", "StyleNew",
    "AutoSum", "FunctionWizard", "CalculateNow", "CalculateFull", "SortAscending", "SortDescending",
    "Filter", "AdvancedFilter", "DataValidation", "RemoveDuplicates", "TextToColumns",
    "Consolidate", "Group", "Ungroup", "Subtotals", "Refresh", "RefreshAll", "PivotTableInsert",
    "PictureInsert", "ClipArtInsert", "ShapeInsert", "SmartArtInsert", "ChartInsert",
    "ScreenshotInsert", "HyperlinkInsert", "SymbolInsert", "Equation", "TextBoxInsert",
    "TableInsert", "HeaderInsert", "FooterInsert", "PageNumberInsert",
    "ViewNormal", "ViewPageLayout", "ViewPageBreakPreview", "ViewFullScreen",
    "ZoomIn", "ZoomOut", "Zoom100", "WindowNew", "WindowArrangeAll", "FreezePanes",
    "SplitWindow", "SwitchWindows", "ViewGridlines", "ViewHeadings", "ViewFormulaBar",
    "Spelling", "Thesaurus", "Research", "Translate", "ReviewNewComment",
    "ReviewDeleteComment", "ReviewPreviousComment", "ReviewNextComment", "ReviewShowAllComments",
    "ProtectSheet", "ProtectWorkbook", "ShareWorkbook", "TrackChanges",
    "VisualBasic", "Macros", "RecordMacro", "DesignMode", "ControlProperties",
    "ViewCode", "AddInManager", "ComAddInsDialog",
    "HappyFace", "SadFace", "Heart", "Diamond", "Star", "Sun", "Moon", "Cloud",
    "Lightning", "Snowflake", "Drop", "Flame", "Cross", "CheckMark", "Cancel",
    "Info", "Help", "Warning", "Error", "Lock", "Unlock", "Key", "Gear", "Tools",
    "User", "Users", "Mail", "MailMerge", "Attach", "Send", "Calendar", "Clock",
    "Calculator", "Camera", "Search", "Zoom", "Flag", "Tag", "Pin", "Unpin",
    "ThumbsUp", "ThumbsDown", "Hand", "Pointer", "ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight",
    "Play", "Pause", "Stop", "Record", "FastForward", "Rewind",
    "ColorWheel", "Eyedropper", "FillColor", "LineColor", "Shadow", "Reflection",
    "Glow", "SoftEdges", "Bevel", "3DRotation", "BringForward", "SendBackward",
    "AlignObjectsLeft", "AlignObjectsCenter", "AlignObjectsRight",
    "GroupObjects", "UngroupObjects", "RotateRight", "RotateLeft",
    "DatabaseInsert", "DatabaseDelete", "DatabaseQuery", "FormRun",
    "Euro", "Dollar", "Percent", "Comma", "DecimalIncrease", "DecimalDecrease",
    "TableStyle", "SparklineInsert", "SlicerInsert", "TimelineInsert",
])

STARTER_TEMPLATES: dict[str, tuple[str, str]] = {
    "basic_medium": (
        "Basic & Medium (Standard Tab)",
        f'<customUI xmlns="{OFFICE_2010_NS}" onLoad="OnRibbonLoad">\n'
        '    <ribbon>\n'
        '        <tabs>\n'
        '            <tab id="tabStandardTools" label="Tools &amp; Reports">\n'
        '                <group id="grpQuickActions" label="Quick Actions">\n'
        '                    <button id="btnRefreshData" label="Refresh Data" size="large" imageMso="Refresh" onAction="OnRefreshData" supertip="Refresh all data connections and queries."/>\n'
        '                    <button id="btnExportPdf" label="Export PDF" size="large" imageMso="FilePrint" onAction="OnExportPdf" supertip="Export the active sheet to PDF."/>\n'
        '                    <separator id="sepQuick_1"/>\n'
        '                    <button id="btnValidate" label="Validate" size="normal" imageMso="CheckMark" onAction="OnValidateData"/>\n'
        '                    <button id="btnClearFilters" label="Clear Filters" size="normal" imageMso="Filter" onAction="OnClearFilters"/>\n'
        '                </group>\n'
        '                <group id="grpOptions" label="Options">\n'
        '                    <checkBox id="chkAutoCalc" label="Auto Calculate" onAction="OnToggleAutoCalc"/>\n'
        '                    <toggleButton id="tglPreviewMode" label="Preview Mode" size="normal" imageMso="PrintPreview" onAction="OnTogglePreviewMode"/>\n'
        '                    <dropDown id="ddReportView" label="View" sizeString="WWWWWWWW" onAction="OnSelectReportView">\n'
        '                        <item id="itmSummary" label="Summary"/>\n'
        '                        <item id="itmDetailed" label="Detailed"/>\n'
        '                        <item id="itmChartOnly" label="Chart Only"/>\n'
        '                    </dropDown>\n'
        '                    <editBox id="ebFilterText" label="Filter" sizeString="WWWWWWWWWW" onChange="OnFilterTextChange"/>\n'
        '                </group>\n'
        '            </tab>\n'
        '        </tabs>\n'
        '    </ribbon>\n'
        '</customUI>',
    ),
    "advanced_all": (
        "Advanced (All Controls)",
        f'<customUI xmlns="{OFFICE_2010_NS}" onLoad="OnRibbonLoad">\n'
        '    <ribbon>\n'
        '        <tabs>\n'
        '            <tab id="tabAdvancedAllControls" label="All Controls">\n'
        '                <group id="grpAdvButtons" label="Buttons &amp; Menus">\n'
        '                    <button id="btnAdvAction" label="Run Action" size="large" imageMso="Play" onAction="OnRunAdvAction" supertip="Execute primary workflow."/>\n'
        '                    <toggleButton id="tglAdvLock" label="Lock Mode" size="large" imageMso="Lock" onAction="OnToggleAdvLock"/>\n'
        '                    <splitButton id="splAdvExport" size="large">\n'
        '                        <button id="btnSplitExport" label="Export" imageMso="ExportMore" onAction="OnSplitExport"/>\n'
        '                        <menu id="mnuSplitExport">\n'
        '                            <button id="btnSplitCsv" label="Export CSV" imageMso="FileSaveAs" onAction="OnExportCsv"/>\n'
        '                            <toggleButton id="tglSplitCompress" label="Compress Output" onAction="OnToggleCompress"/>\n'
        '                            <menuSeparator id="msepSplit_1" title="Options"/>\n'
        '                            <checkBox id="chkSplitHeaders" label="Include Headers" onAction="OnToggleHeaders"/>\n'
        '                        </menu>\n'
        '                    </splitButton>\n'
        '                    <menu id="mnuAdvUtilities" label="Utilities" size="large" imageMso="Tools">\n'
        '                        <button id="btnUtilAudit" label="Run Audit" imageMso="CheckMark" onAction="OnRunAudit"/>\n'
        '                        <menu id="mnuUtilNested" label="Sub-Tools">\n'
        '                            <button id="btnUtilSubReset" label="Reset Cache" imageMso="Refresh" onAction="OnResetCache"/>\n'
        '                        </menu>\n'
        '                        <menuSeparator id="msepUtil_1"/>\n'
        '                        <checkBox id="chkUtilVerbose" label="Verbose Log" onAction="OnToggleVerbose"/>\n'
        '                    </menu>\n'
        '                    <dynamicMenu id="dynAdvQuickList" label="Dynamic List" size="large" imageMso="BulletedList" getContent="OnGetDynamicContent"/>\n'
        '                    <dialogBoxLauncher>\n'
        '                        <button id="btnAdvLauncher" onAction="OnOpenGroupLauncher" screentip="More Settings"/>\n'
        '                    </dialogBoxLauncher>\n'
        '                </group>\n'
        '                <group id="grpAdvInputs" label="Inputs &amp; Galleries">\n'
        '                    <labelControl id="lblAdvHeader" label="Parameters:"/>\n'
        '                    <editBox id="ebAdvSearch" label="Search" sizeString="WWWWWWWWWW" onChange="OnAdvSearchChange"/>\n'
        '                    <dropDown id="ddAdvCategory" label="Category" sizeString="WWWWWWWW" onAction="OnSelectAdvCategory">\n'
        '                        <item id="itmCatFinance" label="Finance"/>\n'
        '                        <item id="itmCatSales" label="Sales"/>\n'
        '                    </dropDown>\n'
        '                    <comboBox id="cboAdvTarget" label="Target" sizeString="WWWWWWWW" onChange="OnChangeAdvTarget">\n'
        '                        <item id="itmTargetSheet1" label="Sheet1"/>\n'
        '                        <item id="itmTargetSummary" label="Summary"/>\n'
        '                    </comboBox>\n'
        '                    <checkBox id="chkAdvArchived" label="Include Archived" onAction="OnToggleArchived"/>\n'
        '                    <gallery id="galAdvPresets" label="Presets" size="large" imageMso="TableStyle" columns="2" rows="2" onAction="OnSelectPreset">\n'
        '                        <item id="itmPresetClean" label="Clean"/>\n'
        '                        <item id="itmPresetCompact" label="Compact"/>\n'
        '                        <button id="btnGalleryBrowse" label="Browse All..." onAction="OnBrowsePresets"/>\n'
        '                    </gallery>\n'
        '                </group>\n'
        '                <group id="grpAdvLayout" label="Layout Containers">\n'
        '                    <buttonGroup id="bgrAdvAlign">\n'
        '                        <button id="btnAlignLeft" label="Left" imageMso="AlignLeft" showLabel="false" onAction="OnAlignLeft"/>\n'
        '                        <button id="btnAlignCenter" label="Center" imageMso="AlignCenter" showLabel="false" onAction="OnAlignCenter"/>\n'
        '                        <button id="btnAlignRight" label="Right" imageMso="AlignRight" showLabel="false" onAction="OnAlignRight"/>\n'
        '                        <toggleButton id="tglAdvBold" label="Bold" imageMso="Bold" showLabel="false" onAction="OnToggleBold"/>\n'
        '                    </buttonGroup>\n'
        '                    <separator id="sepAdvLayout_1"/>\n'
        '                    <box id="boxAdvHoriz" boxStyle="horizontal">\n'
        '                        <labelControl id="lblBoxPrefix" label="Key:"/>\n'
        '                        <editBox id="ebBoxKey" sizeString="WWWWWW" onChange="OnBoxKeyChange"/>\n'
        '                        <button id="btnBoxApply" label="Apply" imageMso="AcceptInvitation" onAction="OnApplyBoxKey"/>\n'
        '                    </box>\n'
        '                    <box id="boxAdvVert" boxStyle="vertical">\n'
        '                        <checkBox id="chkBoxNotify" label="Notify" onAction="OnToggleNotify"/>\n'
        '                        <dropDown id="ddBoxMode" label="Mode" sizeString="WWWWWW" onAction="OnSelectBoxMode">\n'
        '                            <item id="itmModeAuto" label="Auto"/>\n'
        '                            <item id="itmModeManual" label="Manual"/>\n'
        '                        </dropDown>\n'
        '                    </box>\n'
        '                </group>\n'
        '            </tab>\n'
        '        </tabs>\n'
        '    </ribbon>\n'
        '</customUI>',
    ),
}
