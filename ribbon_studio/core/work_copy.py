"""
Working-copy lifecycle for an opened Office document.

Layering used by the studio:
- Original file  : opened document. Saved directly on 'Save', or to a new destination on 'Save As'.
- Working copy   : hidden `.~erd_<name>` file beside the original. It is the DOCUMENT layer
                   (sheets, VBA project): VBA COM scans and signature edits run on it in place.
- Memory         : the RIBBON layer (RibbonNode model, XML editor text, custom PNG icons).
- Save           : working copy + in-memory ribbon -> saved directly to the opened file.
- Save As        : working copy + in-memory ribbon -> saved to a newly specified file.

The working copy lives in the original's folder so relative paths stored in the document
(external links, linked files) resolve exactly as they do for the original.
"""

from dataclasses import dataclass
import os
import shutil
import sys
import tempfile

WORK_COPY_PREFIX = ".~erd_"
OUTPUT_SUFFIX = ""


def default_output_path(source_path: str) -> str:
    """Return the output path for an opened document (directly the source file)."""
    return os.path.abspath(source_path)


def work_copy_path_for(source_path: str) -> str:
    """Return the working-copy path that belongs to `source_path`."""
    abs_src = os.path.abspath(source_path)
    return os.path.join(os.path.dirname(abs_src), WORK_COPY_PREFIX + os.path.basename(abs_src))


def is_work_copy_path(path: str) -> bool:
    return os.path.basename(path).startswith(WORK_COPY_PREFIX)


def set_hidden(path: str, hidden: bool) -> None:
    """Best-effort toggle of the Windows hidden attribute (no-op elsewhere)."""
    if sys.platform != "win32" or not os.path.exists(path):
        return
    try:
        import ctypes

        attr = _FILE_ATTRIBUTE_HIDDEN if hidden else _FILE_ATTRIBUTE_NORMAL
        ctypes.windll.kernel32.SetFileAttributesW(str(path), attr)
    except Exception:
        # Cosmetic only: a visible working copy still works the same way.
        pass


def find_leftover_work_copy(source_path: str) -> str | None:
    """Return a working copy left behind by a previous session (e.g. after a crash)."""
    path = work_copy_path_for(source_path)
    return path if os.path.exists(path) else None


def _remove_file(path: str) -> None:
    set_hidden(path, False)
    os.remove(path)


@dataclass
class WorkCopy:
    """A hidden working copy of `source_path` that all document operations act on."""

    source_path: str
    path: str
    source_mtime: float
    recovered: bool = False

    def source_changed(self) -> bool:
        """True when the original was modified on disk after this working copy was made."""
        try:
            return os.path.getmtime(self.source_path) != self.source_mtime
        except OSError:
            return False

    def acknowledge_source(self) -> None:
        """Accept the original's current state (stop reporting it as changed)."""
        try:
            self.source_mtime = os.path.getmtime(self.source_path)
        except OSError:
            pass

    def refresh_from_source(self) -> None:
        """Re-copy the original over the working copy (drops edits made in the working copy)."""
        _copy_into_place(self.source_path, self.path)
        self.source_mtime = os.path.getmtime(self.source_path)
        self.recovered = False

    def discard(self) -> None:
        if os.path.exists(self.path):
            try:
                _remove_file(self.path)
            except OSError:
                pass


def _copy_into_place(source_path: str, dest_path: str) -> None:
    """Copy via a temp file so a half-written working copy never appears under its real name."""
    dest_dir = os.path.dirname(dest_path)
    fd, tmp = tempfile.mkstemp(prefix=WORK_COPY_PREFIX + "tmp_", suffix=".part", dir=dest_dir)
    os.close(fd)
    try:
        shutil.copyfile(source_path, tmp)
        if os.path.exists(dest_path):
            _remove_file(dest_path)
        os.replace(tmp, dest_path)
    except BaseException:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise
    set_hidden(dest_path, True)


def create_work_copy(source_path: str, reuse_existing: bool = False) -> WorkCopy:
    """
    Create (or, with `reuse_existing`, recover) the working copy for `source_path`.
    The original is only read here.
    """
    if is_work_copy_path(source_path):
        raise ValueError("This is a studio working copy. Please open the original document.")
    abs_src = os.path.abspath(source_path)
    if not os.path.exists(abs_src):
        raise FileNotFoundError(f"Office file not found:\n{abs_src}")

    path = work_copy_path_for(abs_src)
    recovered = reuse_existing and os.path.exists(path)
    if not recovered:
        _copy_into_place(abs_src, path)
    return WorkCopy(
        source_path=abs_src,
        path=path,
        source_mtime=os.path.getmtime(abs_src),
        recovered=recovered,
    )
