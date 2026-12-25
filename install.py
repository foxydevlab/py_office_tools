#!/usr/bin/env python3
"""
install.py — Cross-Platform Installer & Launcher Setup for py_office_tools
Supports Linux, macOS, and Windows (Python 3.10+).
"""

import os
import platform
import shutil
import stat
import subprocess
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent
VENV_DIR = PROJECT_ROOT / ".venv"
REQ_FILE = PROJECT_ROOT / "requirements.txt"
CONFIG_EXAMPLE = PROJECT_ROOT / "config.example.json"
CONFIG_FILE = PROJECT_ROOT / "config.json"


def run_cmd(cmd: list[str], label: str) -> None:
    print(f"\n==> {label}...")
    subprocess.run(cmd, check=True)


def get_venv_python() -> Path:
    if platform.system() == "Windows":
        return VENV_DIR / "Scripts" / "python.exe"
    return VENV_DIR / "bin" / "python"


def create_user_launcher(venv_python: Path) -> None:
    system = platform.system()
    menu_script = PROJECT_ROOT / "menu.py"

    if system in ("Linux", "Darwin"):
        bin_dir = Path.home() / ".local" / "bin"
        bin_dir.mkdir(parents=True, exist_ok=True)
        launcher = bin_dir / "office-tools"
        content = (
            "#!/usr/bin/env bash\n"
            f'exec "{venv_python}" "{menu_script}" "$@"\n'
        )
        launcher.write_text(content, encoding="utf-8")
        launcher.chmod(launcher.stat().st_mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)
        print(f"Installed launcher: {launcher}")
        if str(bin_dir) not in os.environ.get("PATH", ""):
            print(f"Note: Add '{bin_dir}' to your PATH to run 'office-tools' from anywhere.")
    elif system == "Windows":
        win_bin = Path.home() / "AppData" / "Local" / "Microsoft" / "WindowsApps"
        if win_bin.exists():
            launcher = win_bin / "office-tools.cmd"
            content = f'@echo off\r\n"{venv_python}" "{menu_script}" %*\r\n'
            launcher.write_text(content, encoding="utf-8")
            print(f"Installed Windows launcher: {launcher}")


def check_optional_system_tools() -> None:
    print("\n==> Checking optional system tools...")
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        print(f"  [OK] LibreOffice found: {soffice}")
    else:
        print("  [Optional] LibreOffice not found (needed only for DOCX/ODT -> PDF conversion).")

    if platform.system() == "Linux":
        kdialog = shutil.which("kdialog")
        if kdialog:
            print(f"  [OK] kdialog found: {kdialog}")
        else:
            print("  [Optional] kdialog not found (will fall back cleanly to CLI path prompts).")


def main() -> int:
    print(f"Setting up py_office_tools in: {PROJECT_ROOT}")
    if sys.version_info < (3, 10):
        print("Error: Python 3.10 or newer is required.", file=sys.stderr)
        return 1

    if not VENV_DIR.exists():
        run_cmd([sys.executable, "-m", "venv", str(VENV_DIR)], "Creating virtual environment (.venv)")
    else:
        print("\n==> Virtual environment (.venv) already exists; reusing it.")

    venv_python = get_venv_python()
    run_cmd([str(venv_python), "-m", "pip", "install", "--upgrade", "pip"], "Upgrading pip")

    if REQ_FILE.is_file():
        run_cmd([str(venv_python), "-m", "pip", "install", "-r", str(REQ_FILE)], "Installing dependencies")

    if CONFIG_EXAMPLE.is_file() and not CONFIG_FILE.exists():
        shutil.copy2(CONFIG_EXAMPLE, CONFIG_FILE)
        print(f"\n==> Created local config.json from {CONFIG_EXAMPLE.name}")

    for folder in ("output", "logs", "templates"):
        (PROJECT_ROOT / folder).mkdir(parents=True, exist_ok=True)

    create_user_launcher(venv_python)
    check_optional_system_tools()

    print("\nSetup complete! Launch anytime via:")
    print(f"  {venv_python} {PROJECT_ROOT / 'menu.py'}")
    print("  or simply run: office-tools")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
