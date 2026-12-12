"""Module entrypoint (`python -m crate_app`) and frozen .exe entry."""
from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path


def _ensure_std_streams() -> None:
    """Windowed pythonw / PyInstaller console=False sets stdout/stderr to None."""
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")


_ensure_std_streams()

from crate_app.desktop import default_workspace_dir, load_preferences
from crate_app.server import run_server


def main() -> int:
    is_frozen = getattr(sys, "frozen", False)
    p = argparse.ArgumentParser(prog="crate_app", description="Run Crate Designer Studio")
    p.add_argument("--host", default="127.0.0.1")
    p.add_argument("--port", type=int, default=8765)
    p.add_argument("--no-browser", action="store_true")
    p.add_argument("--desktop", action="store_true", default=is_frozen)
    p.add_argument("--browser", action="store_true", help="Force browser mode instead of native desktop window")
    p.add_argument("--workspace", type=Path, default=None)
    args = p.parse_args()

    ws = args.workspace
    if ws is None:
        base_ws = default_workspace_dir()
        prefs = load_preferences(base_ws)
        saved_ws = str(prefs.get("workspace_dir") or "").strip()
        ws = Path(saved_ws) if saved_ws and Path(saved_ws).is_dir() else base_ws

    run_server(
        host=args.host,
        port=args.port,
        open_browser=not args.no_browser,
        desktop=False if args.browser else bool(args.desktop),
        workspace_dir=ws,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
