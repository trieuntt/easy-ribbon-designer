"""
Application metadata, resource path resolution, High-DPI configuration,
and lightweight persistent user settings.
"""

import ctypes
import json
import os
import sys
import tempfile
from pathlib import Path
from typing import Any

__version__ = "5.0"
__app_name__ = "Office Ribbon Studio"
__description__ = "Lightweight Tree-First Office Ribbon Designer (customUI / customUI14)"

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
    """Load persistent user settings (recent files, last directory)."""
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
    """Persist user settings safely via an atomic temp-file swap."""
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


def _normalize_recent_list(raw: Any, existing_only: bool) -> list[str]:
    if not isinstance(raw, list):
        return []
    seen: set[str] = set()
    result: list[str] = []
    for item in raw:
        if not isinstance(item, str) or not item.strip():
            continue
        norm = os.path.abspath(item.strip())
        key = os.path.normcase(norm)
        if key in seen:
            continue
        if existing_only and not os.path.isfile(norm):
            continue
        seen.add(key)
        result.append(norm)
    return result


def get_recent_files(existing_only: bool = True) -> list[str]:
    """Return recently opened Office document paths (deduplicated)."""
    settings = load_user_settings()
    return _normalize_recent_list(settings.get("recent_files", []), existing_only)


def add_recent_file(file_path: str, max_items: int = 8) -> list[str]:
    """Record a file path at the top of the recent files list and persist."""
    if not file_path:
        return get_recent_files()
    norm = os.path.abspath(file_path)
    settings = load_user_settings()
    existing = [
        p
        for p in _normalize_recent_list(settings.get("recent_files", []), existing_only=True)
        if os.path.normcase(p) != os.path.normcase(norm)
    ]
    updated = [norm] + existing[: max(0, max_items - 1)]
    settings["recent_files"] = updated
    settings["last_directory"] = os.path.dirname(norm)
    save_user_settings(settings)
    return updated


def clear_recent_files() -> None:
    """Clear the persistent recent files list."""
    settings = load_user_settings()
    settings["recent_files"] = []
    save_user_settings(settings)


def _parse_window_size(settings: dict[str, Any]) -> tuple[int, int] | None:
    w = settings.get("window_width")
    h = settings.get("window_height")
    if isinstance(w, int) and isinstance(h, int) and not isinstance(w, bool) and not isinstance(h, bool):
        if w >= 700 and h >= 420:
            return w, h
    return None


def _parse_sash_ratio(settings: dict[str, Any]) -> float | None:
    val = settings.get("sash_ratio")
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        ratio = float(val)
        if 0.20 <= ratio <= 0.80:
            return ratio
    return None


def get_window_size() -> tuple[int, int] | None:
    """Return saved `(width, height)` if valid integers exist in user settings."""
    return _parse_window_size(load_user_settings())


def get_sash_ratio() -> float | None:
    """Return saved Tree/Properties sash ratio in `[0.20, 0.80]` if valid."""
    return _parse_sash_ratio(load_user_settings())


def get_window_layout() -> tuple[tuple[int, int] | None, float | None]:
    """Read saved `(window_size, sash_ratio)` in a single `settings.json` load."""
    settings = load_user_settings()
    return _parse_window_size(settings), _parse_sash_ratio(settings)


def save_window_size(
    width: int | None = None,
    height: int | None = None,
    *,
    sash_ratio: float | None = None,
) -> None:
    """Persist normal window `(width, height)` and/or `sash_ratio` to user settings."""
    settings = load_user_settings()
    changed = False
    if width is not None and height is not None and width >= 700 and height >= 420:
        if settings.get("window_width") != int(width) or settings.get("window_height") != int(height):
            settings["window_width"] = int(width)
            settings["window_height"] = int(height)
            changed = True
    if sash_ratio is not None and 0.20 <= sash_ratio <= 0.80:
        rounded = round(float(sash_ratio), 4)
        if settings.get("sash_ratio") != rounded:
            settings["sash_ratio"] = rounded
            changed = True
    if changed:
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


# Typography & high-contrast semantic colors for native ttk widgets (WCAG AA/AAA on light surfaces)
FONT_UI = ("Segoe UI", 9)
FONT_UI_TITLE = ("Segoe UI", 10)
FONT_UI_SMALL = ("Segoe UI", 9)
FONT_CODE = ("Consolas", 10)

C_TEXT = "#0F172A"
C_TEXT_SECONDARY = "#334155"
C_TEXT_MUTED = "#475569"
C_PRIMARY = "#1D4ED8"
C_FOCUS = "#0078D7"
C_BORDER = "#CBD5E1"
C_SURFACE_CODE = "#F8FAFC"
C_SELECT_BG = "#DBEAFE"
C_SUCCESS = "#15803D"
C_DANGER = "#B91C1C"
C_WARNING = "#92400E"
C_TREE_EVENT = "#6D28D9"
C_TREE_WARNING = "#92400E"
C_TREE_GROUP = "#0F766E"
