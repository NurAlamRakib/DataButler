"""Entry point used by PyInstaller to build the standalone DataButler.exe (CLI).

Usage after building:  DataButler.exe clean myfile.xlsx
                       DataButler.exe ask myfile.xlsx "total sales by region"
                       DataButler.exe watch
"""

import multiprocessing
import os
import sys


def _run() -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    from databutler.cli import main

    return main()


if __name__ == "__main__":
    multiprocessing.freeze_support()
    # make relative default folders (e.g. watch inbox) resolve next to where the user ran the exe
    os.environ.setdefault("PYTHONIOENCODING", "utf-8")
    sys.exit(_run())
