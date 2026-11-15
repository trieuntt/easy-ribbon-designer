"""
Application metadata, resource path resolution, High-DPI configuration,
and WCAG AA/AAA calibrated Slate & Sky Light design palette.
"""

import ctypes
import sys
from pathlib import Path

# =============================================================================
# PROJECT METADATA
# =============================================================================
__version__ = "3.0"
__app_name__ = "Office Ribbon Studio"
__description__ = "Office Ribbon UI Designer, XML Editor & VBA Macro Manager (customUI14)"
__publisher__ = ""

PACKAGE_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = PACKAGE_DIR.parent


def resource_path(relative_path: str) -> str:
    """Resolve asset paths safely for Dev, Nuitka, and PyInstaller builds."""
    candidates = []
    if hasattr(sys, "_MEIPASS"):
        candidates.append(Path(sys._MEIPASS) / relative_path)
    candidates.append(PROJECT_ROOT / relative_path)
    candidates.append(Path(sys.executable).resolve().parent / relative_path)

    for candidate in candidates:
        if candidate.exists():
            return str(candidate)
    return str(candidates[0])


def enable_high_dpi() -> None:
    """Enable per-monitor / system DPI awareness on Windows before GUI init."""
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


# =============================================================================
# DESIGN PALETTE (Clean High-Contrast Slate & Sky Light Theme)
# =============================================================================
C_BG_WINDOW = "#eef2f6"         # Soft Slate background
C_BG_CARD = "#ffffff"           # Pure white card background
C_TEXT_PRIMARY = "#0f172a"      # Slate 900 (High contrast AAA)
C_TEXT_SECONDARY = "#334155"    # Slate 700 (AAA)
C_TEXT_MUTED = "#475569"        # Slate 600 (AAA contrast 7.58:1 on white)
C_BORDER = "#b8c4d4"            # Crisp Slate outline 1px
C_BORDER_FOCUS = "#0ea5e9"      # Sky 500 focus outline

# Unified Selection Colors (Across Treeview, Code Editors & Text Inputs)
C_SEL_BG = "#cbeafe"            # Soft Sky 100 selection highlight
C_CODE_FOCUS_BG = "#e0f2fe"     # Code focus band: XML of the tree-selected node, the picked VBA Sub
C_SEL_FG = "#0c4a6e"            # Deep Sky 900 selection text
C_TREE_BG = "#ffffff"
C_TREE_FG = "#0f172a"
C_TREE_SEL_BG = C_SEL_BG
C_TREE_SEL_FG = C_SEL_FG
C_TREE_HOVER_BG = "#f0f6fa"     # Ultra-soft Slate/Sky hover for tree rows

# Button Colors (Optimized for WCAG AA/AAA text legibility)
C_BTN_NORMAL_BG = "#d8e2ee"     # Tactile secondary button
C_BTN_NORMAL_FG = "#0f172a"
C_BTN_NORMAL_ACTIVE = "#c3d0e0"   # hover / pressed
C_BTN_DISABLED_FG = "#64748b"     # disabled text: 3.6:1 on C_BTN_NORMAL_BG (normal text 13.6:1)

C_ACCENT = "#0369a1"            # Sky 700: primary buttons (white text 5.93:1 WCAG AA)
C_ACCENT_HOVER = "#075985"      # Sky 800 hover (7.56:1 WCAG AAA)

C_SUCCESS = "#15803d"           # Forest Green 700 (success marks - white text 5.02:1 WCAG AA)

C_WARNING = "#b45309"           # Amber 700 (Warning - 5.02:1 WCAG AA)
C_DANGER = "#b91c1c"            # Red 700 (Delete / Clean UI - 6.73:1 WCAG AA & 5.30:1 on #fee2e2)

C_BTN_DANGER_HOVER = "#fee2e2"  # Red 100 hover surface for Delete & Clean UI (C_DANGER 5.30:1 WCAG AA)

# XML Syntax Colors (Calibrated for >= 4.7:1 contrast on both normal & selection bg)
C_XML_TAG = "#0369a1"           # Sky 700 (Bold) - 5.78:1 normal / 4.73:1 selected
C_XML_ATTR = "#92400e"          # Amber 800 - 6.91:1 normal / 5.65:1 selected
C_XML_STRING = "#166534"        # Forest Emerald 800 - 6.95:1 normal / 5.68:1 selected
C_XML_COMMENT = "#475569"       # Slate 600 (Italic) - 7.38:1 normal / 6.04:1 selected
C_XML_BRACKET = "#334155"       # Slate 700 - 10.09:1 normal / 8.25:1 selected

# Code Editor Gutter & VBA Syntax Colors (Calibrated >= 4.7:1 on normal & C_SEL_BG)
C_GUTTER_BG = "#f1f5f9"         # Slate 100 line-number gutter
C_GUTTER_FG = "#475569"         # Slate 600 (6.92:1 on C_GUTTER_BG)
C_GUTTER_ACTIVE_BG = "#e2e8f0"  # Slate 200 active line highlight in gutter
C_GUTTER_ACTIVE_FG = "#0369a1"  # Sky 700 bold (4.81:1 on C_GUTTER_ACTIVE_BG)

C_VBA_KEYWORD = "#0369a1"       # Sky 700 (Bold) - 5.78:1 normal / 4.73:1 selected
C_VBA_TYPE = "#6d28d9"          # Violet 700 - 6.92:1 normal / 5.66:1 selected
C_VBA_PROC = "#115e59"          # Teal 800 (Bold) - 7.39:1 normal / 6.04:1 selected
C_VBA_STRING = C_XML_STRING     # Forest Emerald 800 - 6.95:1 normal / 5.68:1 selected
C_VBA_COMMENT = C_XML_COMMENT   # Slate 600 (Italic) - 7.38:1 normal / 6.04:1 selected
C_VBA_NUMBER = C_XML_ATTR       # Amber 800 - 6.91:1 normal / 5.65:1 selected
