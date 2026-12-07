"""Application entrypoint for the modern PySide6 ExcelGuard desktop GUI."""

from __future__ import annotations

import sys
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import QApplication

from excelguard.ui.main_window import ExcelGuardModernWindow


def configure_high_dpi() -> None:
    """Configure crisp Windows Per-Monitor HiDPI scaling before QApplication creation."""
    QApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
    )


def create_application(argv: list[str] | None = None) -> QApplication:
    configure_high_dpi()
    app = QApplication.instance()
    if not isinstance(app, QApplication):
        app = QApplication(argv if argv is not None else sys.argv)
    app.setApplicationName("ExcelGuard")
    app.setOrganizationName("ExcelGuard")
    app.setStyle("Fusion")
    font = QFont("Segoe UI", 10)
    app.setFont(font)
    return app


def main(
    *,
    default_output_dir: Path | None = None,
    workflows_dir: Path | None = None,
) -> int:
    app = create_application()
    win = ExcelGuardModernWindow(
        default_output_dir=default_output_dir,
        workflows_dir=workflows_dir,
        auto_probe=False,
    )
    win.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
