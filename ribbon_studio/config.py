"""
Application metadata, resource path resolution, High-DPI configuration,
and WCAG AA/AAA calibrated Slate & Sky Light design palette.
"""

import ctypes
import json
import os
import sys
import tempfile
from pathlib import Path
from typing import Any

# =============================================================================
# PROJECT METADATA
# =============================================================================
__version__ = "3.0"
__app_name__ = "Office Ribbon Studio"
__description__ = "Office Ribbon UI Designer, XML Editor & VBA Macro Manager (customUI / customUI14)"
__publisher__ = ""

PACKAGE_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = PACKAGE_DIR.parent

_SETTINGS_PATH_OVERRIDE: Path | None = None


def get_settings_path() -> Path:
    """Return path to persistent user settings JSON file."""
    if _SETTINGS_PATH_OVERRIDE is not None:
        return Path(_SETTINGS_PATH_OVERRIDE)
    base = os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA")
    root = Path(base) if base else Path.home() / ".config"
    return root / "OfficeRibbonStudio" / "settings.json"


def load_user_settings() -> dict[str, Any]:
    """Load persistent user settings (recent files, last directory, split ratio)."""
    path = get_settings_path()
    try:
        if path.is_file():
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
    except Exception:
        pass
    return {}


def save_user_settings(settings: dict[str, Any]) -> None:
    """Persist user settings to disk safely via an atomic temp-file swap."""
    path = get_settings_path()
    tmp_path: str | None = None
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        payload = json.dumps(settings, indent=2, ensure_ascii=False)
        fd, tmp_path = tempfile.mkstemp(prefix=".settings_", suffix=".tmp", dir=str(path.parent))
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(payload)
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(tmp_path, path)
    except Exception:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


def get_recent_files(existing_only: bool = True) -> list[str]:
    """Return list of recently opened Office document paths (deduplicated, valid files first)."""
    settings = load_user_settings()
    raw = settings.get("recent_files", [])
    if not isinstance(raw, list):
        return []
    seen: set[str] = set()
    result: list[str] = []
    for item in raw:
        if not isinstance(item, str) or not item.strip():
            continue
        norm = os.path.abspath(item.strip())
        if os.path.basename(norm).startswith(".~erd_"):
            continue
        key = os.path.normcase(norm)
        if key in seen:
            continue
        if existing_only and not os.path.isfile(norm):
            continue
        seen.add(key)
        result.append(norm)
    return result


def add_recent_file(file_path: str, max_items: int = 10) -> list[str]:
    """Record a file path at the top of the recent files list and persist."""
    if not file_path:
        return get_recent_files()
    norm = os.path.abspath(file_path)
    if os.path.basename(norm).startswith(".~erd_"):
        return get_recent_files()
    settings = load_user_settings()
    existing = [
        p
        for p in get_recent_files(existing_only=True)
        if os.path.normcase(p) != os.path.normcase(norm)
    ]
    updated = [norm] + existing[: max(0, max_items - 1)]
    settings["recent_files"] = updated
    settings["last_directory"] = os.path.dirname(norm)
    save_user_settings(settings)
    return updated


def remove_recent_file(file_path: str) -> list[str]:
    """Remove a specific file path (e.g. deleted file) from the recent files list."""
    if not file_path:
        return get_recent_files()
    target = os.path.normcase(os.path.abspath(file_path))
    settings = load_user_settings()
    updated = [
        p
        for p in get_recent_files(existing_only=False)
        if os.path.normcase(p) != target
    ]
    settings["recent_files"] = updated
    save_user_settings(settings)
    return updated


def clear_recent_files() -> None:
    """Clear the persistent recent files list."""
    settings = load_user_settings()
    settings["recent_files"] = []
    save_user_settings(settings)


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
C_BORDER_HOVER = "#94a3b8"      # Slate 400 hover border
C_BORDER_FOCUS = "#0ea5e9"      # Sky 500 focus outline
C_SURFACE_SUBTLE = "#f1f5f9"    # Slate 100 subtle container/section bg
C_SURFACE_MUTED = "#f8fafc"     # Slate 50 readonly/muted surface
C_SURFACE_ALT = "#fafbfc"       # Ultra-light inspector key column bg
C_EDITOR_BG = "#fbfcfe"         # Soft paper-white code editor background
C_ROW_DIVIDER = "#eef2f7"       # Hairline property grid divider
C_CHIP_BG = "#e2e8f0"           # Slate 200 action chip / header pill
C_CHIP_HOVER = "#cbd5e1"        # Slate 300 action chip hover
C_TEXT_DISABLED = "#94a3b8"     # Slate 400 disabled label / icon fg
C_RADIO_SELECTED_BG = "#eef6ff" # Selected option row tint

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
C_SUCCESS_BG = "#dcfce7"        # Green 100 inline success banner

C_WARNING = "#b45309"           # Amber 700 (Warning - 5.02:1 WCAG AA)
C_WARNING_BG = "#fffbeb"        # Amber 50 inline warning banner
C_DANGER = "#b91c1c"            # Red 700 (Delete / Clean UI - 6.73:1 WCAG AA & 5.30:1 on #fee2e2)
C_DANGER_HOVER = "#991b1b"      # Red 800 danger button hover
C_ERROR_BG = "#fee2e2"          # Red 100 error line / banner background
C_SEARCH_MATCH_BG = "#fef08a"   # Yellow 200 search match highlight
C_SEARCH_ACTIVE_BG = "#fde047"  # Yellow 300 active search match highlight

# Typography Scale
FONT_UI_BODY = ("Segoe UI", 9)
FONT_UI_BODY_BOLD = ("Segoe UI", 9, "bold")
FONT_UI_BODY_ITALIC = ("Segoe UI", 9, "italic")
FONT_UI_TITLE = ("Segoe UI", 10, "bold")
FONT_UI_HEADING = ("Segoe UI", 11, "bold")
FONT_UI_CAPTION = ("Segoe UI", 8)
FONT_UI_CAPTION_BOLD = ("Segoe UI", 8, "bold")
FONT_UI_TREE = ("Segoe UI", 10)
FONT_UI_TREE_ITALIC = ("Segoe UI", 10, "italic")
FONT_CODE = ("Consolas", 10)
FONT_CODE_SM = ("Consolas", 9)
FONT_CODE_SM_BOLD = ("Consolas", 9, "bold")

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
