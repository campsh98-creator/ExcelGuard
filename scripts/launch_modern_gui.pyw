"""Development windowless launcher for the modern PySide6 ExcelGuard desktop GUI."""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from excelguard.ui.app import main  # noqa: E402

if __name__ == "__main__":
    raise SystemExit(main())
