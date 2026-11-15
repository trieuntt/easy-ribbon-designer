"""
build.py
────────
Script biên dịch Office Ribbon Studio v3.0 sang EXE nguyên bản bằng Nuitka.
Được gọi từ build_exe.bat hoặc chạy trực tiếp bằng: python build.py
"""

import os
import shutil
import stat
import subprocess
import sys
import tempfile
import time
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
ASSETS_DIR = BASE_DIR / "assets"
ICON_ICO = ASSETS_DIR / "app.ico"
APP_PY = BASE_DIR / "app.py"
DIST_DIR = BASE_DIR / "dist"
MAKE_ICON_PY = BASE_DIR / "make_icon.py"
LOG_FILE = BASE_DIR / "build.log"
BUILD_WORK_DIR = Path(tempfile.gettempdir()) / "OfficeRibbonStudio_nuitka_build"


def _force_writable(func, path, _exc_info) -> None:
    try:
        os.chmod(path, stat.S_IWRITE)
        func(path)
    except OSError:
        pass


def _remove_tree_safe(path: Path, retries: int = 5) -> None:
    """Remove a directory tree (clearing read-only bits & retrying if locked by Defender/Drive)."""
    if not path.exists():
        return
    for _ in range(retries):
        shutil.rmtree(path, onerror=_force_writable)
        if not path.exists():
            return
        time.sleep(0.5)


def _run_logged(cmd, log_fp) -> int:
    """Run subprocess, streaming output live to console and `build.log`."""
    env = os.environ.copy()
    env["PYTHONUNBUFFERED"] = "1"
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
        sys.stdout.write(line)
        sys.stdout.flush()
        log_fp.write(line)
        log_fp.flush()
    return proc.wait()


def main():
    with LOG_FILE.open("w", encoding="utf-8", errors="replace") as log_fp:
        def log(msg: str = "") -> None:
            print(msg, flush=True)
            log_fp.write(msg + "\n")
            log_fp.flush()

        log("=" * 64)
        log("   Office Ribbon Studio v3.0 - Nuitka C++ Compiler")
        log("=" * 64)
        log(f"[*] Python: {sys.executable} (v{sys.version.split()[0]})")
        log(f"[*] Thu muc du an: {BASE_DIR}")
        log(f"[*] File log: {LOG_FILE}")
        log()

        # 1. Đảm bảo app.ico đã sẵn sàng
        if not ICON_ICO.exists():
            log("[*] Khoi tao icon da phan giai assets/app.ico...")
            if _run_logged([sys.executable, str(MAKE_ICON_PY)], log_fp) != 0:
                log("[!] Khong the tao file icon. Vui long kiem tra make_icon.py!")
                return 1

        # 2. Kiểm tra Nuitka, zstandard, pillow (KHÔNG tự cài: chỉ cài theo version đã ghim & review)
        log("[*] Kiem tra thu vien Nuitka, Zstandard, Pillow...")
        missing = []
        try:
            from nuitka.Version import getNuitkaVersion
            log(f"    [+] Nuitka da cai dat (v{getNuitkaVersion()})")
        except ImportError:
            missing.append("nuitka")

        try:
            import zstandard  # noqa: F401
            log("    [+] Zstandard: san sang")
        except ImportError:
            missing.append("zstandard")

        try:
            import PIL
            log(f"    [+] Pillow: san sang (v{PIL.__version__})")
        except ImportError:
            missing.append("Pillow")

        if missing:
            log(f"    [!] Thieu thu vien: {', '.join(missing)}")
            log("    [!] Ghim version trong requirements-build.txt (da review), roi chay:")
            log(f'        "{sys.executable}" -m pip install -r requirements-build.txt')
            return 1

        # 3. Chuẩn bị thư mục build tạm ngoài Google Drive để tránh bị khóa file khi đóng gói
        DIST_DIR.mkdir(parents=True, exist_ok=True)
        for leftover in ("app.build", "app.dist", "app.onefile-build"):
            _remove_tree_safe(DIST_DIR / leftover)
        BUILD_WORK_DIR.mkdir(parents=True, exist_ok=True)
        temp_exe = BUILD_WORK_DIR / "OfficeRibbonStudio.exe"
        if temp_exe.exists():
            try:
                temp_exe.unlink()
            except OSError:
                pass

        # 4. Cấu hình Nuitka Arguments
        cmd = [
            sys.executable,
            "-m", "nuitka",
            "--standalone",
            "--onefile",
            "--windows-console-mode=disable",
            f"--windows-icon-from-ico={ICON_ICO}",
            f"--include-data-dir={ASSETS_DIR}=assets",
            "--enable-plugin=tk-inter",
            "--assume-yes-for-downloads",
            "--product-name=Office Ribbon Studio",
            "--file-version=3.0.0.0",
            "--product-version=3.0.0.0",
            "--file-description=Office Ribbon UI Designer, XML Editor and VBA Macro Manager",
            f"--output-dir={BUILD_WORK_DIR}",
            "--output-filename=OfficeRibbonStudio.exe",
            str(APP_PY)
        ]

        log()
        log("[*] Bat dau bien dich ma C++ sang file EXE...")
        log(f"[*] Thu muc tam Nuitka (tranh Google Drive/Defender lock): {BUILD_WORK_DIR}")
        log("[*] Qua trinh nay mat khoang 1 - 2 phut. Vui long doi...")
        log()

        returncode = _run_logged(cmd, log_fp)

        target_exe = DIST_DIR / "OfficeRibbonStudio.exe"
        if temp_exe.exists():
            shutil.copy2(temp_exe, target_exe)

        # Dọn thư mục tạm an toàn (không làm fail bản build nếu antivirus còn đang quét)
        for sub in ("app.build", "app.dist", "app.onefile-build"):
            _remove_tree_safe(BUILD_WORK_DIR / sub)

        if returncode == 0 and target_exe.exists():
            size_mb = target_exe.stat().st_size / (1024 * 1024)
            log()
            log("=" * 64)
            log("[OK] BIEN DICH HOAN TAT THANH CONG 100%!")
            log(f"File EXE: {target_exe}")
            log(f"Dung luong: {size_mb:.2f} MB")
            log(f"File log: {LOG_FILE}")
            log("=" * 64)
            try:
                os.startfile(str(DIST_DIR))
            except Exception:
                pass
            return 0
        else:
            log()
            log("=" * 64)
            log(f"[!] BIEN DICH THAT BAI! Ma loi: {returncode}")
            log(f"File log: {LOG_FILE}")
            log("=" * 64)
            return returncode

if __name__ == "__main__":
    try:
        code = main()
    except Exception as e:
        print("\n[!] LOI HE THONG:", e)
        code = 1
    sys.exit(code)
