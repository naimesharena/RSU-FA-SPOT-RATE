#!/usr/bin/env python3
"""Launch the simplified single-sheet GUI (this folder only).

Like the previous FADS launcher: ``python run_app.py`` opens the desktop
GUI window. Double-clicking this file (or Run-GUI.bat) works too.
If Tkinter/a display is unavailable, it prints guidance instead of
flashing closed — use the CLI in that case: ``python code/build_report.py``.
"""
from __future__ import annotations

import argparse
import sys


def main(argv=None):
    parser = argparse.ArgumentParser(description="Open the simplified single-sheet report GUI.")
    parser.parse_args(argv)
    try:
        from gui import main as gui_main
    except ModuleNotFoundError as exc:
        if exc.name not in {"tkinter", "_tkinter"}:
            raise
        print(
            "Tkinter is not installed in this Python, so the GUI window cannot open.\n"
            "Windows/macOS Python bundles Tkinter — reinstall Python from python.org if missing.\n"
            "On Debian/Ubuntu: sudo apt install python3-tk\n"
            "Or generate the report without the GUI:  python code/build_report.py",
            file=sys.stderr,
        )
        return 2
    try:
        gui_main()
    except Exception as exc:
        if exc.__class__.__name__ != "TclError":
            raise
        print(
            f"No graphical display is available ({exc}), so the GUI window cannot open.\n"
            "Run this on your own computer with a desktop, or use the CLI:  python code/build_report.py",
            file=sys.stderr,
        )
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
