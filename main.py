"""Entry point for PDF Unlocker desktop application."""

from __future__ import annotations

import sys
from pathlib import Path

from pdf_unlocker.gui import run_gui


if __name__ == "__main__":
    dropped_args = [Path(arg) for arg in sys.argv[1:] if arg.strip()]
    run_gui(initial_paths=dropped_args or None)
