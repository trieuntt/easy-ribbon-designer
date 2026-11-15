"""Tkinter UI components, panes, vector icon vault, and main studio window."""

from .code_panes import (
    LineNumberGutter,
    SyntaxHighlighter,
    XmlEditorPane,
    build_code_editor_surface,
)
from .dialogs import (
    AssignMacroDialog,
    CustomIconManagerDialog,
    DropdownItemsDialog,
    IconPickerDialog,
    NewNodeAnswer,
    NewNodeDialog,
    SmartMacroFlyout,
    prompt_label_id_dialog,
    prompt_text_dialog,
    show_vba_stub_dialog,
)
from .icons import UIIconVault
from .macro_manager import MacroManagerDialog
from .main_window import RibbonDesignerStudio
from .preview_pane import LivePreviewDialog, LivePreviewPane
from .widgets import (
    FlatDropdownMenu,
    SmartHoverTooltip,
    attach_tooltip,
    bind_flat_combobox,
    bind_hover,
    center_modal,
    create_studio_button,
)

__all__ = [
    "AssignMacroDialog",
    "CustomIconManagerDialog",
    "DropdownItemsDialog",
    "FlatDropdownMenu",
    "IconPickerDialog",
    "LineNumberGutter",
    "LivePreviewDialog",
    "LivePreviewPane",
    "MacroManagerDialog",
    "NewNodeAnswer",
    "NewNodeDialog",
    "RibbonDesignerStudio",
    "SmartHoverTooltip",
    "SmartMacroFlyout",
    "SyntaxHighlighter",
    "UIIconVault",
    "XmlEditorPane",
    "attach_tooltip",
    "bind_flat_combobox",
    "bind_hover",
    "build_code_editor_surface",
    "center_modal",
    "create_studio_button",
    "prompt_label_id_dialog",
    "prompt_text_dialog",
    "show_vba_stub_dialog",
]
