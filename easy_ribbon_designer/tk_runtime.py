"""Prepare Tcl's script library for Windows Python installations when needed."""

import os
from pathlib import Path
import sys
import tempfile
import tkinter as tk
import zipfile

_runtime_dir: tempfile.TemporaryDirectory | None = None


def prepare_tk_runtime() -> None:
    """Use the Python installation's bundled Tcl/Tk archives if Tcl cannot start."""
    global _runtime_dir
    if sys.platform != "win32" or _runtime_dir is not None:
        return
    try:
        tk.Tcl()
        return
    except tk.TclError:
        pass

    tcl_dir = Path(sys.executable).parent / "tcl"
    for tcl_zip in sorted(tcl_dir.glob("libtcl*.zip"), reverse=True):
        tk_zip = tcl_dir / tcl_zip.name.replace("libtcl", "libtk", 1)
        if not tk_zip.is_file():
            continue
        runtime = tempfile.TemporaryDirectory(prefix="easy-ribbon-designer-tk-")
        try:
            for archive_path in (tcl_zip, tk_zip):
                with zipfile.ZipFile(archive_path) as archive:
                    archive.extractall(runtime.name)
            root = Path(runtime.name)
            if not (root / "tcl_library" / "init.tcl").is_file() or not (
                root / "tk_library" / "tk.tcl"
            ).is_file():
                runtime.cleanup()
                continue
            os.environ["TCL_LIBRARY"] = str(root / "tcl_library")
            os.environ["TK_LIBRARY"] = str(root / "tk_library")
            _runtime_dir = runtime
            return
        except (OSError, zipfile.BadZipFile):
            runtime.cleanup()
            raise
