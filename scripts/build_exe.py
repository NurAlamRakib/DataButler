"""Build a single-file Windows executable (dist/DataButler.exe) with PyInstaller.

Usage (from the project root):
    pip install pyinstaller
    python scripts/build_exe.py

The executable bundles the CLI (clean / ask / run / chat / watch / commands) with
Python, pandas, numpy, DuckDB, openpyxl, xlsxwriter and rich. Streamlit, matplotlib
and pyarrow are excluded on purpose to keep the file small - the `ui` command and
.parquet input still need the normal Python install.
"""

from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ENTRY = ROOT / "packaging" / "databutler_exe.py"
DIST = ROOT / "dist"
WORK = ROOT / "build" / "pyinstaller"


def main() -> int:
    try:
        import PyInstaller  # noqa: F401
    except Exception:
        print("PyInstaller is not installed. Run:  pip install pyinstaller")
        return 1
    if DIST.exists():
        shutil.rmtree(DIST, ignore_errors=True)
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean", "--onefile", "--console",
        "--name", "DataButler",
        "--distpath", str(DIST),
        "--workpath", str(WORK),
        "--specpath", str(ROOT / "packaging"),
        "--paths", str(ROOT),
        "--collect-all", "duckdb",
        "--collect-all", "openpyxl",
        "--collect-all", "xlsxwriter",
        "--hidden-import", "et_xmlfile",
        "--exclude-module", "streamlit",
        "--exclude-module", "matplotlib",
        "--exclude-module", "pyarrow",
        "--exclude-module", "tkinter",
        "--exclude-module", "PyQt5",
        "--exclude-module", "PySide6",
        "--exclude-module", "IPython",
        str(ENTRY),
    ]
    print(" ".join(cmd))
    code = subprocess.call(cmd, cwd=str(ROOT))
    if code == 0:
        exe = DIST / ("DataButler.exe" if sys.platform == "win32" else "DataButler")
        if exe.exists():
            print(f"\nBuilt: {exe}  ({exe.stat().st_size / (1024 * 1024):.1f} MB)")
    return code


if __name__ == "__main__":
    raise SystemExit(main())
