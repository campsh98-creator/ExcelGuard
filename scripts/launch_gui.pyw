"""Windowless launcher for the ExcelGuard desktop GUI (modern PySide6 + classic fallback)."""

from __future__ import annotations

import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

if sys.platform == "win32":
    # Tcl's Windows search may fail through the uv managed-Python junction.
    tcl_root = Path(sys.base_prefix).resolve() / "tcl"
    for variable, pattern in (("TCL_LIBRARY", "tcl*/init.tcl"), ("TK_LIBRARY", "tk*/tk.tcl")):
        library = next(tcl_root.glob(pattern), None)
        if library is not None:
            os.environ.setdefault(variable, str(library.parent))

from excelguard.gui import main as _classic_main  # noqa: E402


def main(argv: list[str] | None = None) -> int:
    args = sys.argv[1:] if argv is None else argv
    force_classic = any(
        flag in args for flag in ("--classic", "--legacy", "--copilot", "--repair")
    )
    if not force_classic:
        try:
            from excelguard.ui.app import main as _modern_main

            return int(_modern_main())
        except ImportError:
            pass
    _classic_main(
        show_copilot="--copilot" in args,
        show_assistant="--repair" not in args,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
