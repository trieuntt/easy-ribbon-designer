"""
Office Ribbon Studio Package.

Layered architecture:
- config / constants: design tokens, paths, Office RibbonX schemas & presets
- models: hierarchical RibbonNode tree representation
- core: pure Python XML/VBA/OpenXML (and future pywin32 COM) engines
- ui: Tkinter Studio interface, dialogs, live preview, and code panes
"""

from .config import __app_name__, __description__, __publisher__, __version__

__all__ = [
    "__version__",
    "__app_name__",
    "__description__",
    "__publisher__",
]
