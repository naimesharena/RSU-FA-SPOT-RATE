#!/usr/bin/env python3
"""Launch the FADS 2026 desktop GUI, or its optional browser interface."""
from __future__ import annotations

import argparse
import sys


def main(argv=None):
    parser = argparse.ArgumentParser(description="Open the FADS 2026 Form 1 stock report GUI.")
    parser.add_argument("--web", action="store_true", help="Launch the browser interface instead of Tkinter (also works headless)")
    parser.add_argument("--host", default="127.0.0.1", help="Browser server bind address (default: 127.0.0.1; use 0.0.0.0 for a preview)")
    parser.add_argument("--port", type=int, default=8000, help="Browser server port (default: 8000)")
    parser.add_argument("--no-browser", action="store_true", help="Do not automatically open a browser window")
    args = parser.parse_args(argv)
    if args.web:
        from web_gui import main as web_main
        return web_main(args.host, args.port, open_browser=not args.no_browser)
    try:
        from gui import main as desktop_main
        desktop_main()
    except ModuleNotFoundError as exc:
        if exc.name not in {"tkinter", "_tkinter"}:
            raise
        print("Tkinter is not installed in this Python; starting the browser GUI instead. On Debian/Ubuntu install python3-tk for the desktop interface.", file=sys.stderr)
        from web_gui import main as web_main
        return web_main(args.host, args.port, open_browser=not args.no_browser)
    except Exception as exc:
        if exc.__class__.__name__ != "TclError" or not any(word in str(exc).lower() for word in ("no display", "cannot open display", "couldn't connect to display")):
            raise
        print("No graphical display is available; starting the browser GUI instead.", file=sys.stderr)
        from web_gui import main as web_main
        return web_main(args.host, args.port, open_browser=not args.no_browser)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
