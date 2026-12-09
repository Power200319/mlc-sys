"""Build the local Django sidecar bundled with the Electron installer."""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path


BACKEND_DIR = Path(__file__).resolve().parent


def main() -> int:
    separator = os.pathsep
    data_directories = ("config", "templates", "staticfiles")
    command = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean", "--onedir",
        "--name", "mlcis-backend",
        "--distpath", str(BACKEND_DIR / "dist"),
        "--workpath", str(BACKEND_DIR / "build" / "pyinstaller"),
        "--specpath", str(BACKEND_DIR / "build" / "pyinstaller"),
        "--paths", str(BACKEND_DIR),
    ]
    for directory in data_directories:
        source = BACKEND_DIR / directory
        # Frozen Django paths resolve data from the bundle root.
        command.extend(("--add-data", f"{source}{separator}{directory}"))
    for package in (
        "corsheaders", "whitenoise", "openpyxl", "fitz", "docx",
        "waitress", "xlrd", "dj_database_url", "pymupdf",
    ):
        command.extend(("--collect-all", package))
    for package in ("app", "backend"):
        command.extend(("--collect-submodules", package))
    command.extend((
        "--hidden-import", "app.management.commands.run_task_worker",
        str(BACKEND_DIR / "desktop_backend.py"),
    ))
    environment = os.environ.copy()
    environment["PYINSTALLER_CONFIG_DIR"] = str(BACKEND_DIR / "build" / "pyinstaller-config")
    return subprocess.call(command, cwd=BACKEND_DIR, env=environment)


if __name__ == "__main__":
    raise SystemExit(main())
