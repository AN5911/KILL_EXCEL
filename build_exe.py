"""
build_exe.py
------------
Packages KillExcel into a single standalone Windows executable (dist/KillExcel.exe)
using PyInstaller so any non-technical user can double-click and run it.
"""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent


def build() -> int:
    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onefile",
        "--console",
        "--name",
        "KillExcel",
        "--add-data",
        "static;static",
        "--collect-data",
        "matplotlib",
        "--collect-all",
        "curl_cffi",
        "--collect-submodules",
        "yfinance",
        "--collect-submodules",
        "reportlab",
        "--exclude-module",
        "pyarrow",
        "--exclude-module",
        "streamlit",
        "--exclude-module",
        "plotly",
        "--exclude-module",
        "altair",
        "--exclude-module",
        "pydeck",
        "--exclude-module",
        "tkinter",
        "--exclude-module",
        "customtkinter",
        "--exclude-module",
        "pytest",
        "--hidden-import",
        "uvicorn.logging",
        "--hidden-import",
        "uvicorn.loops",
        "--hidden-import",
        "uvicorn.loops.auto",
        "--hidden-import",
        "uvicorn.protocols",
        "--hidden-import",
        "uvicorn.protocols.http",
        "--hidden-import",
        "uvicorn.protocols.http.auto",
        "--hidden-import",
        "uvicorn.lifespan",
        "--hidden-import",
        "uvicorn.lifespan.on",
        "--hidden-import",
        "lxml.etree",
        "--hidden-import",
        "lxml._elementpath",
        "main.py",
    ]
    print("Running PyInstaller build...")
    proc = subprocess.run(cmd, cwd=str(ROOT))
    if proc.returncode == 0:
        exe_path = ROOT / "dist" / "KillExcel.exe"
        print(f"\nBuild succeeded! Standalone executable ready at:\n  {exe_path}")
    else:
        print("\nBuild failed with exit code:", proc.returncode)
    return proc.returncode


if __name__ == "__main__":
    raise SystemExit(build())
