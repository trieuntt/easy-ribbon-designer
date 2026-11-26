"""
Working-copy lifecycle and per-document backup/staging for an opened Office document.

Layering used by the studio:
- Original file  : opened document. Saved atomically on 'Save', or to a new destination on 'Save As'.
- Working copy   : hidden `.~erd_<name>` file beside the original (with staging fallback in
                   `%LOCALAPPDATA%/OfficeRibbonStudio/staging` if the source directory is read-only).
                   VBA COM scans and signature edits run exclusively on this copy.
- Memory         : the RIBBON layer (RibbonNode model, XML editor text, custom PNG icons).
- Save           : working copy + in-memory ribbon -> verified & atomically written to destination.
- Save As        : working copy + in-memory ribbon -> verified & atomically written to new file,
                   followed by create-then-switch to the new working copy.
"""

from dataclasses import dataclass
import hashlib
import os
import re
import shutil
import sys
import tempfile
import time

WORK_COPY_PREFIX = ".~erd_"
_FILE_ATTRIBUTE_HIDDEN = 0x02
_FILE_ATTRIBUTE_NORMAL = 0x80
_CHUNK_SIZE = 65536

_BACKUP_DIR_OVERRIDE: str | None = None
_STAGING_DIR_OVERRIDE: str | None = None


def _app_data_root() -> str:
    base = os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA") or tempfile.gettempdir()
    return os.path.join(base, "OfficeRibbonStudio")


def default_backup_dir() -> str:
    """Return the user-level backup directory outside any document workspace."""
    if _BACKUP_DIR_OVERRIDE is not None:
        return _BACKUP_DIR_OVERRIDE
    return os.path.join(_app_data_root(), "backups")


def default_staging_dir() -> str:
    """Return fallback staging directory when an opened document's folder is read-only."""
    if _STAGING_DIR_OVERRIDE is not None:
        return _STAGING_DIR_OVERRIDE
    return os.path.join(_app_data_root(), "staging")


def default_output_path(source_path: str) -> str:
    """Return the output path for an opened document (directly the source file)."""
    return os.path.abspath(source_path)


def work_copy_path_for(source_path: str) -> str:
    """Return the primary working-copy path that belongs to `source_path`."""
    abs_src = os.path.abspath(source_path)
    return os.path.join(os.path.dirname(abs_src), WORK_COPY_PREFIX + os.path.basename(abs_src))


def _fallback_work_copy_path(source_path: str) -> str:
    """Return fallback staging path in AppData when `source_path`'s folder is not writable."""
    abs_src = os.path.abspath(source_path)
    path_hash = hashlib.sha1(os.path.normcase(abs_src).encode("utf-8")).hexdigest()[:10]
    return os.path.join(
        default_staging_dir(),
        f"{WORK_COPY_PREFIX}{path_hash}_{os.path.basename(abs_src)}",
    )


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
    for candidate in (work_copy_path_for(source_path), _fallback_work_copy_path(source_path)):
        if os.path.exists(candidate):
            return candidate
    return None


def _remove_file(path: str) -> None:
    set_hidden(path, False)
    os.remove(path)


def _read_sha256(path: str) -> str:
    """Compute SHA-256 hex digest of `path`, or '' on I/O failure."""
    try:
        h = hashlib.sha256()
        with open(path, "rb") as fh:
            while True:
                chunk = fh.read(_CHUNK_SIZE)
                if not chunk:
                    break
                h.update(chunk)
        return h.hexdigest()
    except OSError:
        return ""


def _file_fingerprint(path: str) -> tuple[float, int, str]:
    """Return `(mtime, size_bytes, sha256_hex)` for `path`."""
    try:
        st = os.stat(path)
        return st.st_mtime, st.st_size, _read_sha256(path)
    except OSError:
        return 0.0, -1, ""


def _copy_into_place(source_path: str, dest_path: str) -> None:
    """Copy atomically via a synced temp file without leaving a deletion window."""
    dest_dir = os.path.dirname(os.path.abspath(dest_path))
    os.makedirs(dest_dir, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=WORK_COPY_PREFIX + "tmp_", suffix=".part", dir=dest_dir)
    try:
        with os.fdopen(fd, "wb") as out_fh, open(source_path, "rb") as in_fh:
            while True:
                chunk = in_fh.read(_CHUNK_SIZE)
                if not chunk:
                    break
                out_fh.write(chunk)
            out_fh.flush()
            os.fsync(out_fh.fileno())
        if os.path.exists(dest_path):
            set_hidden(dest_path, False)
        os.replace(tmp, dest_path)
    except BaseException:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        raise
    set_hidden(dest_path, True)


@dataclass
class WorkCopy:
    """A working copy of `source_path` that all document/VBA operations act on."""

    source_path: str
    path: str
    source_mtime: float
    recovered: bool = False
    source_size: int = -1
    source_sha256: str = ""

    def __post_init__(self) -> None:
        if (self.source_size < 0 or not self.source_sha256) and os.path.exists(self.source_path):
            _mtime, size, sha = _file_fingerprint(self.source_path)
            if self.source_size < 0:
                self.source_size = size
            if not self.source_sha256:
                self.source_sha256 = sha

    def source_changed(self) -> bool:
        """True when the original's mtime or size changed on disk after this working copy was made."""
        try:
            st = os.stat(self.source_path)
            return st.st_mtime != self.source_mtime or (
                self.source_size >= 0 and st.st_size != self.source_size
            )
        except OSError:
            return False

    def source_content_changed(self) -> bool:
        """True when the original's byte content (SHA-256) differs from the baseline snapshot."""
        if not self.source_sha256:
            return self.source_changed()
        current_hash = _read_sha256(self.source_path)
        return bool(current_hash) and current_hash != self.source_sha256

    def acknowledge_source(self) -> None:
        """Accept the original's current state (stop reporting it as changed)."""
        mtime, size, sha = _file_fingerprint(self.source_path)
        if size >= 0:
            self.source_mtime = mtime
            self.source_size = size
            self.source_sha256 = sha

    def refresh_from_source(self) -> None:
        """Re-copy the original over the working copy (drops edits made in the working copy)."""
        _copy_into_place(self.source_path, self.path)
        self.acknowledge_source()
        self.recovered = False

    def discard(self) -> None:
        if os.path.exists(self.path):
            try:
                _remove_file(self.path)
            except OSError:
                pass


def create_work_copy(source_path: str, reuse_existing: bool = False) -> WorkCopy:
    """
    Create (or, with `reuse_existing`, recover) the working copy for `source_path`.
    Places `.~erd_<name>` beside the original when writable, falling back to AppData staging
    for read-only folders. The original is only read here.
    """
    if is_work_copy_path(source_path):
        raise ValueError("This is a studio working copy. Please open the original document.")
    abs_src = os.path.abspath(source_path)
    if not os.path.exists(abs_src):
        raise FileNotFoundError(f"Office file not found:\n{abs_src}")

    primary = work_copy_path_for(abs_src)
    fallback = _fallback_work_copy_path(abs_src)

    if reuse_existing:
        existing = primary if os.path.exists(primary) else (fallback if os.path.exists(fallback) else None)
        if existing is not None:
            mtime, size, sha = _file_fingerprint(abs_src)
            return WorkCopy(
                source_path=abs_src,
                path=existing,
                source_mtime=mtime,
                recovered=True,
                source_size=size,
                source_sha256=sha,
            )

    target_path = primary
    try:
        _copy_into_place(abs_src, target_path)
    except PermissionError:
        target_path = fallback
        _copy_into_place(abs_src, target_path)

    mtime, size, sha = _file_fingerprint(abs_src)
    return WorkCopy(
        source_path=abs_src,
        path=target_path,
        source_mtime=mtime,
        recovered=False,
        source_size=size,
        source_sha256=sha,
    )


def _backup_bucket_dir(source_path: str, target_dir: str) -> str:
    """Return a dedicated per-document subfolder inside `target_dir`."""
    abs_src = os.path.abspath(source_path)
    stem, _ext = os.path.splitext(os.path.basename(abs_src))
    safe_stem = re.sub(r'[<>:"/\\|?*]+', "_", stem).strip() or "document"
    path_hash = hashlib.sha1(os.path.normcase(abs_src).encode("utf-8")).hexdigest()[:8]
    return os.path.join(target_dir, f"{safe_stem}__{path_hash}")


def create_session_backup(
    source_path: str,
    backup_dir: str | None = None,
    max_backups: int = 15,
    tag: str = "",
    force: bool = False,
) -> str | None:
    """
    Create a timestamped atomic backup copy of `source_path` inside a per-document bucket.
    Skips creating duplicate identical backups unless `force=True` or `tag` is set.
    Prunes backups beyond `max_backups` per document only (never evicting other documents).
    """
    if not source_path or not os.path.isfile(source_path):
        return None
    root_dir = backup_dir or default_backup_dir()
    bucket_dir = _backup_bucket_dir(source_path, root_dir)
    try:
        os.makedirs(bucket_dir, exist_ok=True)
        if not force and not tag:
            existing = list_session_backups(source_path, backup_dir=root_dir)
            if existing:
                src_hash = _read_sha256(source_path)
                if src_hash and _read_sha256(existing[0]) == src_hash:
                    return existing[0]

        stem, ext = os.path.splitext(os.path.basename(source_path))
        stamp = time.strftime("%Y%m%d_%H%M%S")
        suffix_tag = f"_{re.sub(r'[^A-Za-z0-9_-]+', '_', tag)}" if tag else ""
        backup_path = os.path.join(bucket_dir, f"{stem}__{stamp}{suffix_tag}{ext}")
        idx = 2
        while os.path.exists(backup_path):
            backup_path = os.path.join(bucket_dir, f"{stem}__{stamp}{suffix_tag}_{idx}{ext}")
            idx += 1

        fd, tmp = tempfile.mkstemp(prefix=".~bak_", suffix=".tmp", dir=bucket_dir)
        try:
            with os.fdopen(fd, "wb") as out_fh, open(source_path, "rb") as in_fh:
                while True:
                    chunk = in_fh.read(_CHUNK_SIZE)
                    if not chunk:
                        break
                    out_fh.write(chunk)
                out_fh.flush()
                os.fsync(out_fh.fileno())
            shutil.copystat(source_path, tmp)
            os.replace(tmp, backup_path)
        except BaseException:
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass
            raise

        # Prune oldest backups within THIS document's bucket only
        entries = sorted(
            (
                os.path.join(bucket_dir, f)
                for f in os.listdir(bucket_dir)
                if os.path.isfile(os.path.join(bucket_dir, f)) and not f.startswith(".~bak_")
            ),
            key=lambda p: os.stat(p).st_mtime_ns,
            reverse=True,
        )
        for old_file in entries[max(1, max_backups) :]:
            try:
                os.remove(old_file)
            except OSError:
                pass
        return backup_path
    except OSError:
        return None


def list_session_backups(
    source_path: str | None = None, backup_dir: str | None = None
) -> list[str]:
    """List available backup files (newest first), scoped to `source_path` when given."""
    root_dir = backup_dir or default_backup_dir()
    if not os.path.isdir(root_dir):
        return []
    files: list[str] = []
    try:
        if source_path:
            bucket_dir = _backup_bucket_dir(source_path, root_dir)
            if os.path.isdir(bucket_dir):
                for f in os.listdir(bucket_dir):
                    full = os.path.join(bucket_dir, f)
                    if os.path.isfile(full) and not f.startswith(".~bak_"):
                        files.append(full)
            # Also surface any legacy flat-directory backups matching `<stem>__*`
            stem, ext = os.path.splitext(os.path.basename(source_path))
            prefix = f"{stem}__"
            for f in os.listdir(root_dir):
                full = os.path.join(root_dir, f)
                if (
                    os.path.isfile(full)
                    and f.startswith(prefix)
                    and f.lower().endswith(ext.lower())
                ):
                    files.append(full)
        else:
            for entry in os.listdir(root_dir):
                full = os.path.join(root_dir, entry)
                if os.path.isfile(full) and not entry.startswith(".~bak_"):
                    files.append(full)
                elif os.path.isdir(full):
                    for sub in os.listdir(full):
                        sub_full = os.path.join(full, sub)
                        if os.path.isfile(sub_full) and not sub.startswith(".~bak_"):
                            files.append(sub_full)
        return sorted(files, key=lambda p: os.stat(p).st_mtime_ns, reverse=True)
    except OSError:
        return []
