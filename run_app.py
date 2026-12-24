#!/usr/bin/env python3
"""Repository-level launcher for the FADS 2026 GUI."""
from __future__ import annotations

import runpy
import sys
from pathlib import Path

BASE = Path(__file__).resolve().parent / "FADS-2026"

if __name__ == "__main__":
    sys.path.insert(0, str(BASE))
    app = runpy.run_path(str(BASE / "run_app.py"), run_name="__main__")
