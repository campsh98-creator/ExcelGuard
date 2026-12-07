"""Expandable technical diagnostics drawer with Python syntax highlighting."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from PySide6.QtCore import Signal
from PySide6.QtGui import QColor, QFont, QSyntaxHighlighter, QTextCharFormat
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QPlainTextEdit,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from excelguard.ui.icons import render_icon
from excelguard.ui.theme import DARK_PALETTE, ThemePalette
from excelguard.ui.widgets.animations import CollapsibleSection


class PythonHighlighter(QSyntaxHighlighter):
    """Lightweight theme-aware Python syntax highlighter."""

    _KEYWORDS = (
        "and", "as", "assert", "break", "class", "continue", "def", "del",
        "elif", "else", "except", "False", "finally", "for", "from", "global",
        "if", "import", "in", "is", "lambda", "None", "nonlocal", "not", "or",
        "pass", "raise", "return", "True", "try", "while", "with", "yield",
    )

    def __init__(self, document: Any, palette: ThemePalette = DARK_PALETTE) -> None:
        super().__init__(document)
        self._rules: list[tuple[re.Pattern[str], QTextCharFormat]] = []
        self.set_palette(palette)

    def set_palette(self, palette: ThemePalette) -> None:
        is_dark = palette.mode == "dark"
        kw_fmt = QTextCharFormat()
        kw_fmt.setForeground(QColor("#C084FC" if is_dark else "#7C3AED"))
        kw_fmt.setFontWeight(QFont.Weight.Bold)

        str_fmt = QTextCharFormat()
        str_fmt.setForeground(QColor("#34D399" if is_dark else "#059669"))

        num_fmt = QTextCharFormat()
        num_fmt.setForeground(QColor("#FBBF24" if is_dark else "#D97706"))

        cmt_fmt = QTextCharFormat()
        cmt_fmt.setForeground(QColor(palette.text_muted))
        cmt_fmt.setFontItalic(True)

        fn_fmt = QTextCharFormat()
        fn_fmt.setForeground(QColor("#60A5FA" if is_dark else "#2563EB"))

        kw_pat = r"\b(?:" + "|".join(self._KEYWORDS) + r")\b"
        self._rules = [
            (re.compile(kw_pat), kw_fmt),
            (re.compile(r"\bdef\s+([A-Za-z_]\w*)"), fn_fmt),
            (re.compile(r"\b\d+(?:\.\d+)?\b"), num_fmt),
            (re.compile(r'"[^"\\]*(?:\\.[^"\\]*)*"'), str_fmt),
            (re.compile(r"'[^'\\]*(?:\\.[^'\\]*)*'"), str_fmt),
            (re.compile(r"#[^\n]*"), cmt_fmt),
        ]
        self.rehighlight()

    def highlightBlock(self, text: str) -> None:
        for pattern, fmt in self._rules:
            for match in pattern.finditer(text):
                start, end = match.span()
                self.setFormat(start, end - start, fmt)


class DiagnosticsDrawer(QWidget):
    """Collapsible drawer inside ResultCard for checks, attempts, code, and logs."""

    status_notice = Signal(str)

    def __init__(self, snapshot: dict[str, Any], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._snapshot = snapshot
        self._palette = DARK_PALETTE
        self._build_ui()
        self._populate()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 4, 0, 0)
        root.setSpacing(0)

        checks_cnt = len(self._snapshot.get("checks") or [])
        attempts_cnt = len(self._snapshot.get("attempts") or [])
        self.section = CollapsibleSection(
            f"Dettagli tecnici e Diagnostica ({checks_cnt} verifiche · {attempts_cnt} tentativi)"
        )
        root.addWidget(self.section)

        box = QFrame()
        box.setObjectName("DiagnosticsBox")
        box_lay = QVBoxLayout(box)
        box_lay.setContentsMargins(10, 10, 10, 10)
        box_lay.setSpacing(8)

        self.tabs = QTabWidget()
        box_lay.addWidget(self.tabs)

        # Tab 1: Validation Checks
        self.checks_table = self._make_table(["Verifica", "Esito", "Dettaglio"])
        self.tabs.addTab(self.checks_table, "Verifiche")

        # Tab 2: Attempts & Self-Correction
        self.attempts_table = self._make_table(
            ["#", "Fase", "Esito", "Tempi / Token", "Dettaglio"]
        )
        self.tabs.addTab(self.attempts_table, "Tentativi AI")

        # Tab 3: Python Code
        code_wrap = QWidget()
        code_lay = QVBoxLayout(code_wrap)
        code_lay.setContentsMargins(6, 6, 6, 6)
        code_lay.setSpacing(6)
        code_bar = QHBoxLayout()
        code_bar.addWidget(QLabel("Script Python eseguito localmente in sandbox isolata"))
        code_bar.addStretch(1)
        self.btn_copy_code = QPushButton("Copia codice")
        self.btn_copy_code.setObjectName("GhostBtn")
        self.btn_copy_code.clicked.connect(self._copy_code)
        code_bar.addWidget(self.btn_copy_code)
        code_lay.addLayout(code_bar)

        self.code_viewer = QPlainTextEdit()
        self.code_viewer.setObjectName("CodeViewer")
        self.code_viewer.setReadOnly(True)
        self.code_viewer.setMinimumHeight(170)
        self.code_viewer.setMinimumWidth(0)
        self.code_viewer.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
        self._highlighter = PythonHighlighter(self.code_viewer.document(), self._palette)
        code_lay.addWidget(self.code_viewer)
        self.tabs.addTab(code_wrap, "Codice Python")

        # Tab 4: Sanitized Log & Export
        log_wrap = QWidget()
        log_lay = QVBoxLayout(log_wrap)
        log_lay.setContentsMargins(6, 6, 6, 6)
        log_lay.setSpacing(6)
        log_bar = QHBoxLayout()
        self.btn_copy_diag = QPushButton("Copia diagnostica sanificata")
        self.btn_copy_diag.setObjectName("GhostBtn")
        self.btn_copy_diag.clicked.connect(self.copy_sanitized_diagnostics)
        log_bar.addWidget(self.btn_copy_diag)
        self.btn_export_diag = QPushButton("Esporta diagnostica…")
        self.btn_export_diag.setObjectName("GhostBtn")
        self.btn_export_diag.clicked.connect(self.export_diagnostics)
        log_bar.addWidget(self.btn_export_diag)
        log_bar.addStretch(1)
        log_lay.addLayout(log_bar)

        self.log_viewer = QPlainTextEdit()
        self.log_viewer.setObjectName("LogViewer")
        self.log_viewer.setReadOnly(True)
        self.log_viewer.setMinimumHeight(150)
        log_lay.addWidget(self.log_viewer)
        self.tabs.addTab(log_wrap, "Diagnostica")

        self.section.content_layout.addWidget(box)

    def _make_table(self, headers: list[str]) -> QTableWidget:
        tbl = QTableWidget(0, len(headers))
        tbl.setHorizontalHeaderLabels(headers)
        tbl.verticalHeader().setVisible(False)
        tbl.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        tbl.setSelectionMode(QTableWidget.SelectionMode.NoSelection)
        tbl.setMinimumHeight(140)
        hdr = tbl.horizontalHeader()
        for i in range(len(headers) - 1):
            hdr.setSectionResizeMode(i, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(len(headers) - 1, QHeaderView.ResizeMode.Stretch)
        return tbl

    def _populate(self) -> None:
        checks = self._snapshot.get("checks") or []
        self.checks_table.setRowCount(len(checks))
        for r, chk in enumerate(checks):
            passed = bool(chk.get("passed"))
            self.checks_table.setItem(r, 0, QTableWidgetItem(str(chk.get("name") or "")))
            badge = QTableWidgetItem("PASS" if passed else "FAIL")
            badge.setForeground(
                QColor(self._palette.success if passed else self._palette.error)
            )
            self.checks_table.setItem(r, 1, badge)
            self.checks_table.setItem(r, 2, QTableWidgetItem(str(chk.get("detail") or "")))

        attempts = self._snapshot.get("attempts") or []
        self.attempts_table.setRowCount(len(attempts))
        for r, att in enumerate(attempts):
            ok = bool(att.get("succeeded"))
            self.attempts_table.setItem(r, 0, QTableWidgetItem(f"#{att.get('attempt', r + 1)}"))
            self.attempts_table.setItem(r, 1, QTableWidgetItem(str(att.get("phase") or "")))
            badge = QTableWidgetItem("OK" if ok else "RETRY/FAIL")
            badge.setForeground(
                QColor(self._palette.success if ok else self._palette.warning)
            )
            self.attempts_table.setItem(r, 2, badge)
            timing = (
                f"LLM {att.get('llm_seconds', 0):.1f}s · "
                f"Exec {att.get('exec_seconds', 0):.2f}s · "
                f"{att.get('prompt_tokens', 0)}+{att.get('completion_tokens', 0)} tok"
            )
            self.attempts_table.setItem(r, 3, QTableWidgetItem(timing))
            detail = att.get("error_summary") or "Completato e verificato"
            self.attempts_table.setItem(r, 4, QTableWidgetItem(str(detail)))

        code = self._snapshot.get("code") or "# Nessun codice Python generato"
        self.code_viewer.setPlainText(code)

        lines = [
            f"Run ID: {self._snapshot.get('run_id', '—')}",
            f"Stato: {self._snapshot.get('status', '—')}",
            f"Provider: {self._snapshot.get('provider', '—')} ({self._snapshot.get('model', '—')})",
            f"Tempo: {self._snapshot.get('elapsed_seconds', 0):.2f}s · "
            f"Cache: {'Sì' if self._snapshot.get('from_cache') else 'No'} · "
            f"Excel COM: {'Sì' if self._snapshot.get('used_com') else 'No'}",
        ]
        for chk in checks:
            lines.append(
                f"  [{'PASS' if chk.get('passed') else 'FAIL'}] "
                f"{chk.get('name')}: {chk.get('detail')}"
            )
        if self._snapshot.get("error_detail"):
            lines.append(f"Errore: {self._snapshot.get('error_detail')}")
        for w in self._snapshot.get("warnings") or []:
            lines.append(f"Avviso: {w}")
        self.log_viewer.setPlainText("\n".join(lines))

    def set_expanded(self, expanded: bool, *, animate: bool = True) -> None:
        self.section.set_expanded(expanded, animate=animate)

    def _copy_code(self) -> None:
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText(self.code_viewer.toPlainText())
            self.status_notice.emit("Codice Python copiato negli appunti.")

    def copy_sanitized_diagnostics(self) -> str:
        diag_path_raw = self._snapshot.get("diagnostics_path")
        text = self.log_viewer.toPlainText()
        if diag_path_raw:
            diag_path = Path(diag_path_raw)
            if diag_path.is_file():
                try:
                    text = diag_path.read_text(encoding="utf-8")
                except OSError:
                    pass
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText(text)
        self.status_notice.emit("Diagnostica sanificata copiata negli appunti.")
        return text

    def export_diagnostics(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Esporta diagnostica ExcelGuard",
            f"excelguard-{self._snapshot.get('run_id', 'diag')}.log",
            "Diagnostica (*.log *.json);;Tutti i file (*.*)",
        )
        if path:
            try:
                Path(path).write_text(self.log_viewer.toPlainText(), encoding="utf-8")
                self.status_notice.emit(f"Diagnostica esportata in {Path(path).name}")
            except OSError as exc:
                self.status_notice.emit(f"Errore esportazione: {exc}")

    def apply_theme(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.section.apply_theme(palette)
        self._highlighter.set_palette(palette)
        self.btn_copy_code.setIcon(render_icon("copy", palette.text_secondary, 14))
        self.btn_copy_diag.setIcon(render_icon("copy", palette.text_secondary, 14))
        self.btn_export_diag.setIcon(render_icon("download", palette.text_secondary, 14))
