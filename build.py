"""
build.py
────────
Script biên dịch Easy Ribbon Designer sang EXE nguyên bản bằng Nuitka,
hiển thị chi tiết từng giai đoạn (thời gian, milestone Nuitka, dung lượng và SHA-256).
Được gọi từ build_exe.bat hoặc chạy trực tiếp: python build.py
"""

import argparse
import hashlib
import os
import shutil
import stat
import subprocess
import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
ASSETS_DIR = BASE_DIR / "assets"
ICON_ICO = ASSETS_DIR / "app.ico"
APP_PY = BASE_DIR / "app.py"
DIST_DIR = BASE_DIR / "dist"
MAKE_ICON_PY = BASE_DIR / "make_icon.py"
LOG_FILE = BASE_DIR / "build.log"
BUILD_WORK_DIR = Path(tempfile.gettempdir()) / "EasyRibbonDesigner_nuitka_build"

if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from easy_ribbon_designer.config import __app_name__, __description__, __version__
from project_dependencies import ensure_packages


def _ts() -> str:
    return datetime.now().strftime("%H:%M:%S")


def _fmt_dur(seconds: float) -> str:
    if seconds < 60:
        return f"{seconds:.1f}s"
    mins, secs = divmod(int(round(seconds)), 60)
    return f"{mins}m {secs:02d}s"


def _file_version_quad(version_str: str) -> str:
    parts = [p for p in version_str.strip().split(".") if p.isdigit()]
    while len(parts) < 4:
        parts.append("0")
    return ".".join(parts[:4])


def _force_writable(func, path, _exc_info) -> None:
    try:
        os.chmod(path, stat.S_IWRITE)
        func(path)
    except OSError:
        pass


def _remove_tree_safe(path: Path, retries: int = 5) -> None:
    """Remove a directory tree (clearing read-only bits & retrying if locked)."""
    if not path.exists():
        return
    rm_kwargs = {"onexc": _force_writable} if sys.version_info >= (3, 12) else {"onerror": _force_writable}
    for _ in range(retries):
        shutil.rmtree(path, **rm_kwargs)
        if not path.exists():
            return
        time.sleep(0.5)


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


_NUITKA_MILESTONES = (
    ("Starting Python compilation", "Phan tich ma nguon Python & module dependencies"),
    ("Completed Python level compilation", "Hoan tat toi uu hoa Python AST/SSA"),
    ("Generating source code for C backend", "Sinh ma nguon C/C++"),
    ("Running data composer tool", "Dong goi hang so du lieu (data composer)"),
    ("Running C compilation via Scons", "Bien dich ma C/C++ bang Scons"),
    ("Backend C linking", "Lien ket (link) thu vien C thanh nhieu object"),
    ("tk-inter: Included", "Dong goi tai nguyen Tcl/Tk cho giao dien"),
    ("Included data file", "Nhung asset/icon vao goi ung dung"),
    ("Creating single file from dist folder", "Nen payload thanh 1 file EXE duy nhat (onefile)"),
    ("Running bootstrap binary compilation", "Bien dich bootstrap onefile EXE"),
    ("Onefile payload compression ratio", "Nen xong payload onefile"),
    ("Removing onefile build directory", "Don dep thu muc tam cua Nuitka"),
)


def _run_logged(cmd, log_fp, log_fn=None) -> int:
    """Run subprocess, streaming live output + milestone progress hints to console and `build.log`."""
    env = os.environ.copy()
    env["PYTHONUNBUFFERED"] = "1"
    phase_started = time.monotonic()
    seen_milestones: set[str] = set()

    proc = subprocess.Popen(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
        bufsize=1,
        env=env,
    )
    assert proc.stdout is not None
    for line in proc.stdout:
        for marker, detail in _NUITKA_MILESTONES:
            if marker in line and marker not in seen_milestones:
                seen_milestones.add(marker)
                if log_fn is not None:
                    elapsed = _fmt_dur(time.monotonic() - phase_started)
                    log_fn(f"    -> [{_ts()} | +{elapsed}] {detail}")
        sys.stdout.write(line)
        sys.stdout.flush()
        log_fp.write(line)
        log_fp.flush()
    return proc.wait()


def _check_target_writable(target_exe: Path) -> bool:
    """Return True if `target_exe` does not exist or is not locked by a running process."""
    if not target_exe.exists():
        return True
    try:
        with target_exe.open("r+b"):
            return True
    except OSError:
        return False


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build Easy Ribbon Designer EXE with Nuitka.")
    parser.add_argument(
        "--check",
        action="store_true",
        help="Kiem tra moi truong, icon, quyen ghi file dich va in lenh Nuitka (khong bien dich).",
    )
    args = parser.parse_args(argv)

    total_start = time.monotonic()
    ver_quad = _file_version_quad(__version__)
    target_exe = DIST_DIR / "EasyRibbonDesigner.exe"

    if args.check:
        # --check mode: dry-run preflight without clobbering build.log or dist/
        class _NullLog:
            def write(self, _s: str) -> int:
                return 0
            def flush(self) -> None:
                pass
        log_ctx = _NullLog()
    else:
        log_ctx = LOG_FILE.open("w", encoding="utf-8", errors="replace")

    try:
        log_fp = log_ctx

        def log(msg: str = "") -> None:
            print(msg, flush=True)
            log_fp.write(msg + "\n")
            log_fp.flush()

        def step_banner(idx: int, total: int, title: str) -> float:
            log()
            log(f"[{_ts()}] [Buoc {idx}/{total}] {title}")
            return time.monotonic()

        log("=" * 68)
        log(f"   {__app_name__} v{__version__} - Nuitka EXE Builder")
        log("=" * 68)
        log(f"[*] Bat dau luc : {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        log(f"[*] Python      : {sys.executable} (v{sys.version.split()[0]})")
        log(f"[*] Du an       : {BASE_DIR}")
        log(f"[*] Dich        : {target_exe}")
        if not args.check:
            log(f"[*] File log    : {LOG_FILE}")

        # ------------------------------------------------------------------
        # Buoc 1/5: Kiem tra entry points & tai nguyen icon
        # ------------------------------------------------------------------
        t0 = step_banner(1, 5, "Kiem tra entry point & chuan bi tai nguyen assets/app.ico...")
        if not APP_PY.exists():
            log(f"    [!] Khong tim thay file khoi dong: {APP_PY}")
            return 1
        if not (BASE_DIR / "easy_ribbon_designer" / "__init__.py").exists():
            log("    [!] Khong tim thay package easy_ribbon_designer/")
            return 1

        # A check must remain read-only. Normal builds install missing tools.
        build_packages = {"nuitka": "Nuitka", "zstandard": "zstandard"}
        if sys.platform == "win32":
            build_packages["win32com"] = "pywin32"
        if not args.check and not ensure_packages(build_packages):
            return 1

        if not ICON_ICO.exists():
            if args.check:
                log(f"    [!] Chua co {ICON_ICO} (chay `python make_icon.py` truoc khi build).")
                return 1
            log("    [*] Chua co assets/app.ico -> dang chay make_icon.py...")
            if _run_logged([sys.executable, str(MAKE_ICON_PY)], log_fp, log) != 0:
                log("    [!] Khong the tao file icon. Vui long kiem tra make_icon.py!")
                return 1
        log(f"    [+] Entry point & icon san sang ({ICON_ICO.name}, {_fmt_dur(time.monotonic() - t0)})")

        # ------------------------------------------------------------------
        # Buoc 2/5: Kiem tra thu vien build va runtime
        # ------------------------------------------------------------------
        t0 = step_banner(2, 5, "Kiem tra thu vien build (Nuitka, Zstandard) & runtime (Tkinter)...")
        missing = []
        try:
            from nuitka.Version import getNuitkaVersion
            log(f"    [+] Nuitka    : v{getNuitkaVersion()}")
        except ImportError:
            missing.append("nuitka")

        try:
            import zstandard  # noqa: F401
            log("    [+] Zstandard : san sang")
        except ImportError:
            missing.append("zstandard")

        try:
            import tkinter  # noqa: F401
            log(f"    [+] Tkinter   : Tcl/Tk {tkinter.TclVersion}")
        except ImportError:
            missing.append("tkinter")

        if sys.platform == "win32":
            try:
                import pythoncom  # noqa: F401
                import pywintypes  # noqa: F401
                import win32com.client  # noqa: F401
                log("    [+] pywin32   : san sang cho VBA COM")
            except ImportError as exc:
                log(f"    [!] Khong the nap pywin32: {exc}")
                missing.append("pywin32")

        if missing:
            log(f"    [!] Thieu thu vien bat buoc: {', '.join(missing)}")
            log("    [!] Hay cai dat bang lenh:")
            log(f'        "{sys.executable}" -m pip install {" ".join(missing)}')
            return 1

        if not _check_target_writable(target_exe):
            log(f"    [!] File dich dang bi khoa (co the dang mo): {target_exe}")
            log("    [!] Vui long dong EasyRibbonDesigner.exe truoc khi build lai.")
            return 1
        log(f"    [+] Hoan tat kiem tra moi truong ({_fmt_dur(time.monotonic() - t0)})")

        cmd = [
            sys.executable,
            "-m", "nuitka",
            "--standalone",
            "--onefile",
            "--windows-console-mode=disable",
            f"--windows-icon-from-ico={ICON_ICO}",
            f"--include-data-dir={ASSETS_DIR}=assets",
            "--include-package=easy_ribbon_designer",
            "--enable-plugin=tk-inter",
            "--nofollow-import-to=PIL",
            "--nofollow-import-to=PyQt5",
            "--nofollow-import-to=customtkinter",
            "--nofollow-import-to=numpy",
            "--nofollow-import-to=scipy",
            "--assume-yes-for-downloads",
            f"--product-name={__app_name__}",
            f"--file-version={ver_quad}",
            f"--product-version={ver_quad}",
            f"--file-description={__description__}",
            f"--output-dir={BUILD_WORK_DIR}",
            "--output-filename=EasyRibbonDesigner.exe",
        ]
        if sys.platform == "win32":
            cmd.extend([
                "--include-module=pythoncom",
                "--include-module=pywintypes",
                "--include-package=win32com.client",
                "--include-module=win32timezone",
                "--include-module=pywin32_system32",
            ])
        cmd.append(str(APP_PY))

        if args.check:
            log()
            log("[*] Lenh Nuitka se thuc thi:")
            log("    " + subprocess.list2cmdline(cmd))
            log()
            log("[OK] Moi truong san sang de build (--check).")
            return 0

        # ------------------------------------------------------------------
        # Buoc 3/5: Don dep artifact tam & chuan bi thu muc build ngoai Google Drive
        # ------------------------------------------------------------------
        t0 = step_banner(3, 5, "Don dep thu muc build cu & chuan bi workspace bien dich tam...")
        DIST_DIR.mkdir(parents=True, exist_ok=True)
        for leftover in ("app.build", "app.dist", "app.onefile-build"):
            _remove_tree_safe(DIST_DIR / leftover)
        BUILD_WORK_DIR.mkdir(parents=True, exist_ok=True)
        for sub in ("app.build", "app.dist", "app.onefile-build"):
            _remove_tree_safe(BUILD_WORK_DIR / sub)
        temp_exe = BUILD_WORK_DIR / "EasyRibbonDesigner.exe"
        if temp_exe.exists():
            try:
                temp_exe.unlink()
            except OSError:
                pass
        log(f"    [+] Thu muc tam sach se: {BUILD_WORK_DIR} ({_fmt_dur(time.monotonic() - t0)})")

        # ------------------------------------------------------------------
        # Buoc 4/5: Bien dich C++ -> Standalone Onefile EXE bang Nuitka
        # ------------------------------------------------------------------
        t0 = step_banner(4, 5, "Bien dich ma C++ & dong goi Onefile EXE bang Nuitka...")
        log("    [*] Luu y: qua trinh nay thuong mat 1 - 3 phut tuy ccache/CPU.")

        returncode = _run_logged(cmd, log_fp, log)
        log(f"    [*] Giai doan Nuitka ket thuc voi ma: {returncode} ({_fmt_dur(time.monotonic() - t0)})")

        # ------------------------------------------------------------------
        # Buoc 5/5: Copy EXE ve dist/, kiem tra hash SHA-256 & don thu muc tam
        # ------------------------------------------------------------------
        t0 = step_banner(5, 5, "Hoan thien file EXE dich & don dep thu muc tam...")
        copy_error: OSError | None = None
        if temp_exe.exists():
            try:
                shutil.copy2(temp_exe, target_exe)
            except OSError as exc:
                copy_error = exc

        for sub in ("app.build", "app.dist", "app.onefile-build"):
            _remove_tree_safe(BUILD_WORK_DIR / sub)
        for leftover in ("app.build", "app.dist", "app.onefile-build"):
            _remove_tree_safe(DIST_DIR / leftover)

        total_elapsed = _fmt_dur(time.monotonic() - total_start)
        if copy_error is not None:
            log()
            log("=" * 68)
            log(f"[!] Khong the ghi de {target_exe}: {copy_error}")
            log(f"    Hay dong file EXE cu va copy thu cong tu: {temp_exe}")
            log("=" * 68)
            return 1

        if returncode == 0 and target_exe.exists():
            size_mb = target_exe.stat().st_size / (1024 * 1024)
            digest = _sha256_file(target_exe)
            log()
            log("=" * 68)
            log(f"[OK] BIEN DICH HOAN TAT THANH CONG 100%! (Tong thoi gian: {total_elapsed})")
            log(f"     File EXE : {target_exe}")
            log(f"     Phien ban: {__app_name__} v{__version__} ({ver_quad})")
            log(f"     Dung luong: {size_mb:.2f} MB")
            log(f"     SHA-256  : {digest}")
            log(f"     File log : {LOG_FILE}")
            log("=" * 68)
            try:
                os.startfile(str(DIST_DIR))
            except Exception:
                pass
            return 0

        log()
        log("=" * 68)
        log(f"[!] BIEN DICH THAT BAI! Ma loi: {returncode} (Tong thoi gian: {total_elapsed})")
        log(f"    Kiem tra chi tiet tai: {LOG_FILE}")
        log("=" * 68)
        return returncode or 1
    finally:
        if not args.check:
            log_ctx.close()


if __name__ == "__main__":
    try:
        code = main()
    except Exception as exc:
        print("\n[!] LOI HE THONG:", exc)
        code = 1
    sys.exit(code)
