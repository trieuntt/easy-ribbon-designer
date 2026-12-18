"""Install optional tools for local build and icon scripts when missing."""

import importlib
import importlib.util
import subprocess
import sys


def ensure_packages(packages: dict[str, str]) -> bool:
    """Install missing distributions using the current Python interpreter."""
    missing = [
        distribution
        for module, distribution in packages.items()
        if importlib.util.find_spec(module) is None
    ]
    if not missing:
        return True
    print(f"[*] Dang cai dat: {', '.join(missing)}", flush=True)
    try:
        subprocess.run(
            [sys.executable, "-m", "pip", "install", *missing], check=True
        )
    except subprocess.CalledProcessError:
        print("[!] Khong the cai thu vien. Kiem tra pip va ket noi mang.")
        return False
    importlib.invalidate_caches()
    return True
