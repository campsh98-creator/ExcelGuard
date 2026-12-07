"""Assistant result card with workbook actions and expandable diagnostics."""

from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from excelguard.models import WorkbookStatus
from excelguard.ui.icons import render_icon
from excelguard.ui.theme import DARK_PALETTE, ThemePalette
from excelguard.ui.widgets.diagnostics_drawer import DiagnosticsDrawer


class ResultCard(QFrame):
    """Structured AI outcome card inside the conversation stream."""

    preview_requested = Signal(Path, str)
    open_excel_requested = Signal(Path)
    open_folder_requested = Signal(Path)
    use_as_input_requested = Signal(Path)
    save_workflow_requested = Signal(dict)
    status_notice = Signal(str)

    def __init__(self, snapshot: dict[str, Any], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("ResultCard")
        self._snapshot = snapshot
        self._palette = DARK_PALETTE
        self._output_path = (
            Path(snapshot["output_path"]) if snapshot.get("output_path") else None
        )
        self._has_valid_output = bool(
            self._output_path and self._output_path.exists()
        )
        self._status = str(snapshot.get("status") or WorkbookStatus.DA_VERIFICARE.value)
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(10)

        # Header row: status pill + context tags + timing
        hdr = QHBoxLayout()
        hdr.setSpacing(6)

        self.lbl_status = QLabel(self._status)
        if self._status == WorkbookStatus.VALIDATO.value:
            self.lbl_status.setObjectName("BadgeSuccess")
        elif self._status == WorkbookStatus.ERRORE.value:
            self.lbl_status.setObjectName("BadgeError")
        else:
            self.lbl_status.setObjectName("BadgeWarning")
        hdr.addWidget(self.lbl_status)

        if self._snapshot.get("from_cache"):
            b = QLabel("Cache 0 token")
            b.setObjectName("BadgeInfo")
            hdr.addWidget(b)

        attempts = self._snapshot.get("attempts") or []
        if len(attempts) > 1 and self._status == WorkbookStatus.VALIDATO.value:
            b = QLabel(f"Auto-corretto ({len(attempts)} tent.)")
            b.setObjectName("BadgeAccent")
            hdr.addWidget(b)

        if self._snapshot.get("used_com"):
            b = QLabel("Excel COM")
            b.setObjectName("BadgeNeutral")
            hdr.addWidget(b)

        provider = str(self._snapshot.get("provider") or "")
        model = str(self._snapshot.get("model") or "")
        tag = model or provider
        if tag:
            b = QLabel(tag)
            b.setObjectName("BadgeNeutral")
            b.setToolTip(f"{provider} · {model}".strip(" ·"))
            hdr.addWidget(b)

        hdr.addStretch(1)
        elapsed = float(self._snapshot.get("elapsed_seconds") or 0.0)
        lbl_time = QLabel(f"{elapsed:.2f}s")
        lbl_time.setObjectName("SubtleLabel")
        hdr.addWidget(lbl_time)
        root.addLayout(hdr)

        # Plain-language summary / explanation
        explanation = str(self._snapshot.get("explanation") or "").strip()
        if not explanation:
            explanation = (
                "Elaborazione completata."
                if self._status == WorkbookStatus.VALIDATO.value
                else "Elaborazione non completata."
            )
        self.lbl_summary = QLabel(explanation)
        self.lbl_summary.setWordWrap(True)
        self.lbl_summary.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        root.addWidget(self.lbl_summary)

        # Created sheets pills (clickable to focus sheet in preview)
        sheets = list(self._snapshot.get("sheets_created") or [])
        if self._output_path and sheets:
            sheet_row = QHBoxLayout()
            sheet_row.setSpacing(6)
            lbl_f = QLabel(f"File: {self._output_path.name}")
            lbl_f.setObjectName("MutedLabel")
            sheet_row.addWidget(lbl_f)
            for sname in sheets[:6]:
                btn_s = QPushButton(sname.replace("&", "&&"))
                btn_s.setObjectName("PillBtn")
                btn_s.setCursor(Qt.CursorShape.PointingHandCursor)
                btn_s.clicked.connect(
                    lambda _c=False, p=self._output_path, s=sname: self.preview_requested.emit(
                        p, s
                    )
                )
                sheet_row.addWidget(btn_s)
            sheet_row.addStretch(1)
            root.addLayout(sheet_row)

        # Action bar
        act = QHBoxLayout()
        act.setSpacing(5)

        self.btn_open_excel = QPushButton("Apri Excel")
        self.btn_open_excel.setObjectName("PrimaryBtn")
        self.btn_open_excel.setStyleSheet("padding: 5px 9px; font-size: 12px;")
        self.btn_open_excel.setToolTip("Apri il workbook generato in Microsoft Excel")
        self.btn_open_excel.setEnabled(self._has_valid_output)
        self.btn_open_excel.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_open_excel.clicked.connect(self._on_open_excel)
        act.addWidget(self.btn_open_excel)

        self.btn_preview = QPushButton("Anteprima")
        self.btn_preview.setStyleSheet("padding: 5px 8px; font-size: 12px;")
        self.btn_preview.setEnabled(self._has_valid_output)
        self.btn_preview.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_preview.clicked.connect(self._on_preview)
        act.addWidget(self.btn_preview)

        self.btn_use_input = QPushButton("Usa input")
        self.btn_use_input.setStyleSheet("padding: 5px 8px; font-size: 12px;")
        self.btn_use_input.setEnabled(self._has_valid_output)
        self.btn_use_input.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_use_input.setToolTip(
            "Imposta questo workbook come nuovo input per istruzioni successive"
        )
        self.btn_use_input.clicked.connect(self._on_use_as_input)
        act.addWidget(self.btn_use_input)

        self.btn_open_folder = QPushButton("Cartella")
        self.btn_open_folder.setObjectName("GhostBtn")
        self.btn_open_folder.setStyleSheet("padding: 5px 7px; font-size: 12px;")
        self.btn_open_folder.setEnabled(self._output_path is not None)
        self.btn_open_folder.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_open_folder.clicked.connect(self._on_open_folder)
        act.addWidget(self.btn_open_folder)

        can_save_wf = (
            self._status == WorkbookStatus.VALIDATO.value
            and bool(self._snapshot.get("code"))
        )
        self.btn_save_wf = QPushButton("Salva")
        self.btn_save_wf.setObjectName("GhostBtn")
        self.btn_save_wf.setStyleSheet("padding: 5px 7px; font-size: 12px;")
        self.btn_save_wf.setToolTip("Salva come workflow riutilizzabile")
        self.btn_save_wf.setEnabled(can_save_wf)
        self.btn_save_wf.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_save_wf.clicked.connect(
            lambda: self.save_workflow_requested.emit(self._snapshot)
        )
        act.addWidget(self.btn_save_wf)
        act.addStretch(1)
        root.addLayout(act)

        # Collapsible Diagnostics Drawer
        self.diagnostics = DiagnosticsDrawer(self._snapshot, self)
        self.diagnostics.status_notice.connect(self.status_notice.emit)
        root.addWidget(self.diagnostics)

    def _on_open_excel(self) -> None:
        if self._output_path and self._output_path.exists():
            self.open_excel_requested.emit(self._output_path)
            if sys.platform == "win32":
                os.startfile(str(self._output_path))  # noqa: S606

    def _on_preview(self) -> None:
        if self._output_path and self._output_path.exists():
            sheets = self._snapshot.get("sheets_created") or []
            self.preview_requested.emit(self._output_path, str(sheets[0]) if sheets else "")

    def _on_use_as_input(self) -> None:
        if self._output_path and self._output_path.exists():
            self.use_as_input_requested.emit(self._output_path)

    def _on_open_folder(self) -> None:
        if self._output_path is not None:
            self.open_folder_requested.emit(self._output_path.parent)

    def apply_theme(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.btn_open_excel.setIcon(render_icon("external_link", "#FFFFFF", 14))
        self.btn_preview.setIcon(render_icon("spreadsheet", palette.text_primary, 14))
        self.btn_use_input.setIcon(render_icon("refresh", palette.text_primary, 14))
        self.btn_open_folder.setIcon(render_icon("folder_open", palette.text_secondary, 14))
        self.btn_save_wf.setIcon(render_icon("workflow", palette.text_secondary, 14))
        self.diagnostics.apply_theme(palette)
