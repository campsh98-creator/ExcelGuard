"""Conversational prompt composer with attachment chips and workflow pills."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QKeyEvent
from PySide6.QtWidgets import (
    QButtonGroup,
    QFrame,
    QHBoxLayout,
    QPlainTextEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from excelguard.copilot.models import WorkbookProfile
from excelguard.ui.icons import render_icon
from excelguard.ui.theme import DARK_PALETTE, ThemePalette


class _PromptInputEdit(QPlainTextEdit):
    """Multi-line prompt box where Ctrl+Enter submits the instruction."""

    submit_requested = Signal()

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if (
            event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter)
            and event.modifiers() & Qt.KeyboardModifier.ControlModifier
        ):
            self.submit_requested.emit()
            return
        super().keyPressEvent(event)


class ComposerWidget(QFrame):
    """ChatGPT/Cursor-inspired rounded prompt composer docked under the stream."""

    submit_requested = Signal(str)
    cancel_requested = Signal()
    add_excel_requested = Signal()
    attach_doc_requested = Signal()
    remove_workbook_requested = Signal(Path)
    clear_doc_requested = Signal()
    clear_workflow_requested = Signal()
    mode_changed = Signal(str)
    workbook_chip_clicked = Signal(Path)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("ComposerCard")
        self._palette = DARK_PALETTE
        self._is_busy = False
        self._mode = "new_workbook"
        self._profiles: list[WorkbookProfile] = []
        self._doc_label: str = ""
        self._workflow_name: str = ""
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        # Attachment chips row (hidden when empty)
        self.chips_wrap = QWidget()
        self.chips_layout = QHBoxLayout(self.chips_wrap)
        self.chips_layout.setContentsMargins(0, 0, 0, 0)
        self.chips_layout.setSpacing(6)
        self.chips_wrap.setVisible(False)
        root.addWidget(self.chips_wrap)

        # Multi-line text input
        self.text_edit = _PromptInputEdit()
        self.text_edit.setObjectName("ComposerInput")
        self.text_edit.setPlaceholderText(
            "Descrivi cosa vuoi ottenere dai tuoi file Excel (es. riconcilia, filtra, "
            "calcola totali con formule live, crea riepiloghi)…  [Ctrl+Invio per inviare]"
        )
        self.text_edit.setMinimumHeight(64)
        self.text_edit.setMaximumHeight(160)
        self.text_edit.submit_requested.connect(self._on_submit)
        self.text_edit.textChanged.connect(self._auto_resize_input)
        root.addWidget(self.text_edit)

        # Bottom controls row
        bar = QHBoxLayout()
        bar.setSpacing(6)

        self.btn_add_excel = QPushButton("Excel")
        self.btn_add_excel.setObjectName("GhostBtn")
        self.btn_add_excel.setToolTip("Aggiungi file Excel (.xlsx/.xlsm)")
        self.btn_add_excel.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_add_excel.clicked.connect(self.add_excel_requested.emit)
        bar.addWidget(self.btn_add_excel)

        self.btn_attach_doc = QPushButton("Doc")
        self.btn_attach_doc.setObjectName("GhostBtn")
        self.btn_attach_doc.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_attach_doc.setToolTip("Allega istruzioni da PDF, DOCX, TXT o Markdown")
        self.btn_attach_doc.clicked.connect(self.attach_doc_requested.emit)
        bar.addWidget(self.btn_attach_doc)

        # Output mode toggle pills
        self.btn_mode_new = QPushButton("Nuovo")
        self.btn_mode_new.setObjectName("PillBtn")
        self.btn_mode_new.setToolTip("Genera un nuovo file Excel")
        self.btn_mode_new.setCheckable(True)
        self.btn_mode_new.setChecked(True)
        self.btn_mode_copy = QPushButton("Copia")
        self.btn_mode_copy.setObjectName("PillBtn")
        self.btn_mode_copy.setToolTip("Aggiorna una copia del file esistente")
        self.btn_mode_copy.setCheckable(True)
        grp = QButtonGroup(self)
        grp.setExclusive(True)
        grp.addButton(self.btn_mode_new)
        grp.addButton(self.btn_mode_copy)
        self.btn_mode_new.clicked.connect(lambda: self._set_mode_internal("new_workbook"))
        self.btn_mode_copy.clicked.connect(lambda: self._set_mode_internal("transform_existing"))
        bar.addWidget(self.btn_mode_new)
        bar.addWidget(self.btn_mode_copy)

        bar.addStretch(1)

        self.btn_submit = QPushButton("Elabora")
        self.btn_submit.setObjectName("PrimaryBtn")
        self.btn_submit.setMinimumWidth(96)
        self.btn_submit.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_submit.clicked.connect(self._on_submit_or_cancel)
        bar.addWidget(self.btn_submit)

        root.addLayout(bar)

    def _auto_resize_input(self) -> None:
        doc_h = int(self.text_edit.document().size().height())
        lines = max(2, min(doc_h, 6))
        target = max(64, min(155, lines * 22 + 18))
        if abs(self.text_edit.height() - target) > 8:
            self.text_edit.setFixedHeight(target)

    def _set_mode_internal(self, mode: str) -> None:
        self._mode = mode
        self.mode_changed.emit(mode)

    def set_mode(self, mode: str) -> None:
        self._mode = mode
        self.btn_mode_new.setChecked(mode == "new_workbook")
        self.btn_mode_copy.setChecked(mode == "transform_existing")

    def mode(self) -> str:
        return self._mode

    def set_text(self, text: str) -> None:
        self.text_edit.setPlainText(text)

    def text(self) -> str:
        return self.text_edit.toPlainText().strip()

    def clear_text(self) -> None:
        self.text_edit.clear()

    def set_followup_mode(self, is_followup: bool) -> None:
        if is_followup:
            self.text_edit.setPlaceholderText(
                "Aggiungi un'istruzione di follow-up (es. aggiungi una colonna scostamento %, "
                "ordina per totale decrescente)…  [Ctrl+Invio]"
            )
        else:
            self.text_edit.setPlaceholderText(
                "Descrivi cosa vuoi ottenere dai tuoi file Excel (es. riconcilia, filtra, "
                "calcola totali con formule live, crea riepiloghi)…  [Ctrl+Invio per inviare]"
            )

    def set_attachments(
        self,
        profiles: list[WorkbookProfile],
        doc_label: str = "",
        workflow_name: str = "",
    ) -> None:
        self._profiles = list(profiles)
        self._doc_label = doc_label
        self._workflow_name = workflow_name
        self._rebuild_chips()

    def _rebuild_chips(self) -> None:
        while self.chips_layout.count():
            item = self.chips_layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.hide()
                w.setParent(None)
                w.deleteLater()

        has_any = bool(self._profiles or self._doc_label or self._workflow_name)
        self.chips_wrap.setVisible(has_any)
        if not has_any:
            return

        for prof in self._profiles:
            sheets_count = len(prof.sheets)
            rows_count = sum(s.row_count for s in prof.sheets)
            chip = self._make_chip(
                icon="file_excel",
                label=f"{prof.path.name} ({sheets_count} fogli · {rows_count} righe)",
                accent=False,
                on_click=lambda p=prof.path: self.workbook_chip_clicked.emit(p),
                on_remove=lambda p=prof.path: self.remove_workbook_requested.emit(p),
            )
            self.chips_layout.addWidget(chip)

        if self._doc_label:
            chip = self._make_chip(
                icon="file_doc",
                label=self._doc_label,
                accent=False,
                on_click=None,
                on_remove=self.clear_doc_requested.emit,
            )
            self.chips_layout.addWidget(chip)

        if self._workflow_name:
            chip = self._make_chip(
                icon="workflow",
                label=f"Workflow: {self._workflow_name}",
                accent=True,
                on_click=None,
                on_remove=self.clear_workflow_requested.emit,
            )
            self.chips_layout.addWidget(chip)

        self.chips_layout.addStretch(1)

    def _make_chip(
        self,
        *,
        icon: str,
        label: str,
        accent: bool,
        on_click: object | None,
        on_remove: object,
    ) -> QFrame:
        chip = QFrame()
        chip.setObjectName("AttachmentChip")
        lay = QHBoxLayout(chip)
        lay.setContentsMargins(8, 3, 6, 3)
        lay.setSpacing(5)

        text_btn = QPushButton(label.replace("&", "&&"))
        text_btn.setObjectName("GhostBtn")
        text_btn.setIcon(
            render_icon(
                icon,
                self._palette.accent_text if accent else self._palette.success,
                13,
            )
        )
        text_btn.setStyleSheet("padding: 1px 2px; font-size: 12px;")
        if callable(on_click):
            text_btn.setCursor(Qt.CursorShape.PointingHandCursor)
            text_btn.clicked.connect(on_click)
        lay.addWidget(text_btn)

        rm_btn = QPushButton()
        rm_btn.setObjectName("IconBtn")
        rm_btn.setFixedSize(18, 18)
        rm_btn.setIcon(render_icon("close", self._palette.text_muted, 11))
        rm_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        rm_btn.clicked.connect(on_remove)
        lay.addWidget(rm_btn)
        return chip

    def set_busy(self, busy: bool) -> None:
        self._is_busy = busy
        self.btn_add_excel.setEnabled(not busy)
        self.btn_attach_doc.setEnabled(not busy)
        if busy:
            self.btn_submit.setObjectName("DangerBtn")
            self.btn_submit.setText("Interrompi")
            self.btn_submit.setIcon(render_icon("stop", self._palette.error, 14))
        else:
            self.btn_submit.setObjectName("PrimaryBtn")
            self.btn_submit.setText("Elabora")
            self.btn_submit.setIcon(render_icon("send", "#FFFFFF", 14))
        self.btn_submit.style().unpolish(self.btn_submit)
        self.btn_submit.style().polish(self.btn_submit)

    def _on_submit_or_cancel(self) -> None:
        if self._is_busy:
            self.cancel_requested.emit()
        else:
            self._on_submit()

    def _on_submit(self) -> None:
        if not self._is_busy:
            self.submit_requested.emit(self.text())

    def apply_theme(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.btn_add_excel.setIcon(render_icon("plus", palette.text_secondary, 14))
        self.btn_attach_doc.setIcon(render_icon("paperclip", palette.text_secondary, 14))
        self.set_busy(self._is_busy)
        self._rebuild_chips()
