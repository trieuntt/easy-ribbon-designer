"""Tkinter UI components, panes, vector icon vault, and main studio window."""

from .code_panes import (
    LineNumberGutter,
    SyntaxHighlighter,
    build_code_editor_surface,
)
from .dialogs import (
    CustomIconManagerDialog,
    DropdownItemsDialog,
    IconPickerDialog,
    NewNodeAnswer,
    NewNodeDialog,
    prompt_label_id_dialog,
    prompt_text_dialog,
    show_vba_stub_dialog,
)
from .explorer_pane import ExplorerPane
from .icons import UIIconVault
from .icons_pane import CustomIconsPane
from .macro_manager import MacroManagerDialog, MacroManagerPane
from .main_window import RibbonDesignerStudio
from .preview_pane import LivePreviewPane
from .properties_inspector import PropertiesInspector
from .tooltip import NativeTooltip, attach_tooltip, hide_active_tooltip
from .workspace_tabs import WorkspaceTabsPane
from .widgets import (
    FlatDropdownMenu,
    FlatSelector,
    bind_flat_combobox,
    bind_hover,
    center_modal,
    create_studio_button,
)

__all__ = [
    "CustomIconManagerDialog",
    "CustomIconsPane",
    "DropdownItemsDialog",
    "ExplorerPane",
    "FlatDropdownMenu",
    "FlatSelector",
    "IconPickerDialog",
    "LineNumberGutter",
    "LivePreviewPane",
    "MacroManagerDialog",
    "MacroManagerPane",
    "NativeTooltip",
    "NewNodeAnswer",
    "NewNodeDialog",
    "PropertiesInspector",
    "RibbonDesignerStudio",
    "SyntaxHighlighter",
    "UIIconVault",
    "WorkspaceTabsPane",
    "attach_tooltip",
    "bind_flat_combobox",
    "bind_hover",
    "build_code_editor_surface",
    "center_modal",
    "create_studio_button",
    "hide_active_tooltip",
    "prompt_label_id_dialog",
    "prompt_text_dialog",
    "show_vba_stub_dialog",
]
