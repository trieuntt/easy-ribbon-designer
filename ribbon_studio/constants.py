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

POPULAR_ICONS = [
    "HappyFace", "FileSave", "FilePrint", "Tools", "Filter",
    "TableClear", "DatabaseQuery", "Lock", "Refresh", "Star", "Mail",
]
