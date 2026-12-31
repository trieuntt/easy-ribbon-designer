"""Bootstrap dependencies for scripts run from source."""

import importlib.util
import subprocess
import sys


def office_packages() -> dict[str, str]:
    return {"win32com": "pywin32"} if sys.platform == "win32" else {}


def ensure_packages(packages: dict[str, str]) -> bool:
    """Restart the calling script after installation, or return False on failure."""
    missing = [
        distribution
        for module, distribution in packages.items()
        if importlib.util.find_spec(module) is None
    ]
    if not missing:
        return True
    print(f"[*] Dang cai dat: {', '.join(missing)}", flush=True)
    try:
        if importlib.util.find_spec("pip") is None:
            subprocess.run([sys.executable, "-m", "ensurepip", "--upgrade"], check=True)
        subprocess.run(
            [sys.executable, "-m", "pip", "install", "--disable-pip-version-check",
             "--no-input", *missing], check=True
        )
    except (OSError, subprocess.CalledProcessError) as exc:
        print(f"[!] Khong the cai thu vien. Kiem tra pip, quyen ghi va ket noi mang. {exc}")
        return False

    # A fresh interpreter processes new user site directories and pywin32's .pth.
    # Verify before restarting so an unusable installation cannot loop.
    modules = [name for name, package in packages.items() if package in missing]
    try:
        probe = "import importlib, sys\nfor name in sys.argv[1:]: importlib.import_module(name)"
        subprocess.run([sys.executable, "-c", probe, *modules], check=True)
        result = subprocess.run([sys.executable, *sys.orig_argv[1:]])
    except (OSError, subprocess.CalledProcessError) as exc:
        print(f"[!] Khong the nap thu vien sau khi cai: {exc}")
        return False
    raise SystemExit(result.returncode)
