"""Modern themed secondary workspace for deterministic Excel inspection & repair."""

from __future__ import annotations

import os
import sys
import threading
from pathlib import Path

from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from excelguard.batch import discover_workbooks
from excelguard.models import (
    AnalysisResult,
    BatchSummary,
    CorrectionPlan,
    RulesConfig,
    WorkbookReport,
    WorkbookStatus,
)
from excelguard.reporter import export_reports
from excelguard.rules import RulesConfigError, load_rules
from excelguard.ui.backend_bridge import RepairWorker
from excelguard.ui.icons import render_icon
from excelguard.ui.theme import DARK_PALETTE, ThemePalette


class RepairAuditView(QWidget):
    """Deterministic offline batch analysis, formula/pivot repair, and validation view."""

    def __init__(self, output_dir: Path, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._palette = DARK_PALETTE
        self.output_dir = Path(output_dir)
        self.selected_inputs: list[Path] = []
        self.discovered_files: list[Path] = []
        self.rules_path: Path | None = None
        self.last_analyses: list[tuple[AnalysisResult, CorrectionPlan]] = []
        self.last_summary: BatchSummary | None = None
        self.is_busy = False
        self._cancel_event = threading.Event()

        self._worker = RepairWorker(self)
        self._worker.analyze_progress.connect(self._on_analyze_item)
        self._worker.analyze_finished.connect(self._on_analyze_done)
        self._worker.repair_progress.connect(self._on_repair_progress)
        self._worker.repair_finished.connect(self._on_repair_done)
        self._worker.failed.connect(self._on_worker_error)

        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 14, 18, 14)
        root.setSpacing(12)

        # Header + IO card
        io_card = QFrame()
        io_card.setObjectName("Card")
        io_lay = QVBoxLayout(io_card)
        io_lay.setContentsMargins(14, 12, 14, 12)
        io_lay.setSpacing(8)

        title_row = QHBoxLayout()
        t = QLabel("Controllo & Riparazione Deterministica (100% Offline)")
        t.setObjectName("TitleLabel")
        title_row.addWidget(t)
        title_row.addStretch(1)
        badge = QLabel("SHA-256 Protetto")
        badge.setObjectName("BadgeSuccess")
        title_row.addWidget(badge)
        io_lay.addLayout(title_row)

        r1 = QHBoxLayout()
        self.lbl_inputs = QLabel("Origine: Nessun file o cartella selezionata")
        self.lbl_inputs.setObjectName("MutedLabel")
        r1.addWidget(self.lbl_inputs, 1)
        self.btn_files = QPushButton("Seleziona File…")
        self.btn_files.clicked.connect(self._choose_files)
        r1.addWidget(self.btn_files)
        self.btn_folder = QPushButton("Cartella…")
        self.btn_folder.clicked.connect(self._choose_folder)
        r1.addWidget(self.btn_folder)
        self.btn_rules = QPushButton("Regole JSON…")
        self.btn_rules.setObjectName("GhostBtn")
        self.btn_rules.clicked.connect(self._choose_rules)
        r1.addWidget(self.btn_rules)
        io_lay.addLayout(r1)

        r2 = QHBoxLayout()
        self.lbl_output = QLabel(f"Output: {self.output_dir}")
        self.lbl_output.setObjectName("SubtleLabel")
        r2.addWidget(self.lbl_output, 1)
        self.btn_analyze = QPushButton("1. Analizza")
        self.btn_analyze.clicked.connect(self.start_analyze)
        r2.addWidget(self.btn_analyze)
        self.btn_repair = QPushButton("2. Correggi e Valida")
        self.btn_repair.setObjectName("PrimaryBtn")
        self.btn_repair.clicked.connect(lambda: self.start_repair(use_com=True))
        r2.addWidget(self.btn_repair)
        self.btn_cancel = QPushButton("Annulla")
        self.btn_cancel.setEnabled(False)
        self.btn_cancel.clicked.connect(self.cancel_processing)
        r2.addWidget(self.btn_cancel)
        self.btn_export = QPushButton("Esporta report")
        self.btn_export.setEnabled(False)
        self.btn_export.clicked.connect(lambda: self.export_report(interactive=True))
        r2.addWidget(self.btn_export)
        self.btn_open_out = QPushButton("Apri output")
        self.btn_open_out.setObjectName("GhostBtn")
        self.btn_open_out.clicked.connect(self._open_output)
        r2.addWidget(self.btn_open_out)
        io_lay.addLayout(r2)

        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        io_lay.addWidget(self.progress)
        self.lbl_status = QLabel("Pronto. Seleziona workbook o cartelle Excel da analizzare.")
        self.lbl_status.setObjectName("MutedLabel")
        io_lay.addWidget(self.lbl_status)
        root.addWidget(io_card)

        # KPI Strip
        kpi_row = QHBoxLayout()
        kpi_row.setSpacing(10)
        self._kpi_labels: dict[str, QLabel] = {}
        for key, label in (
            ("analizzati", "ANALIZZATI"),
            ("validati", "VALIDATI"),
            ("gia_corretti", "GIÀ CORRETTI"),
            ("revisione", "REVISIONE MANUALE"),
            ("errori", "ERRORI"),
        ):
            card = QFrame()
            card.setObjectName("StatCard")
            c_lay = QVBoxLayout(card)
            c_lay.setContentsMargins(12, 8, 12, 8)
            c_lay.setSpacing(2)
            t_lbl = QLabel(label)
            t_lbl.setObjectName("SectionTitle")
            v_lbl = QLabel("0")
            v_lbl.setStyleSheet("font-size: 20px; font-weight: 700;")
            c_lay.addWidget(t_lbl)
            c_lay.addWidget(v_lbl)
            self._kpi_labels[key] = v_lbl
            kpi_row.addWidget(card, 1)
        root.addLayout(kpi_row)

        # Tabs: Summary / Findings / Before-After
        self.tabs = QTabWidget()
        self.tbl_summary = self._make_table(
            ["Workbook", "Stato", "Anomalie", "Proposte", "Applicate", "Tempo", "Dettaglio"]
        )
        self.tbl_findings = self._make_table(
            ["Workbook", "Tipo", "Severità", "Posizione", "Auto-fix", "Azione", "Descrizione"]
        )
        self.tbl_changes = self._make_table(
            ["Workbook", "Posizione", "Azione", "Prima", "Dopo", "Validata"]
        )
        self.tabs.addTab(self.tbl_summary, "Riepilogo")
        self.tabs.addTab(self.tbl_findings, "Problemi e Correzioni")
        self.tabs.addTab(self.tbl_changes, "Prima / Dopo")
        root.addWidget(self.tabs, 1)

    def _make_table(self, headers: list[str]) -> QTableWidget:
        tbl = QTableWidget(0, len(headers))
        tbl.setHorizontalHeaderLabels(headers)
        tbl.verticalHeader().setVisible(False)
        tbl.setAlternatingRowColors(True)
        tbl.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        hdr = tbl.horizontalHeader()
        for i in range(len(headers) - 1):
            hdr.setSectionResizeMode(i, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(len(headers) - 1, QHeaderView.ResizeMode.Stretch)
        return tbl

    def set_inputs(self, paths: list[Path]) -> None:
        self.selected_inputs = [Path(p) for p in paths]
        self.discovered_files = discover_workbooks(self.selected_inputs)
        if not self.discovered_files:
            self.lbl_inputs.setText("Origine: Nessun file Excel trovato")
        elif len(self.discovered_files) == 1:
            self.lbl_inputs.setText(f"Origine: {self.discovered_files[0].name}")
        else:
            self.lbl_inputs.setText(
                f"Origine: {len(self.discovered_files)} workbook "
                f"(primo: {self.discovered_files[0].name})"
            )

    def set_output_dir(self, path: Path) -> None:
        self.output_dir = Path(path)
        self.lbl_output.setText(f"Output: {self.output_dir}")

    def set_rules_path(self, path: Path | None) -> None:
        self.rules_path = Path(path) if path else None

    def _load_active_rules(self) -> RulesConfig | None:
        try:
            return load_rules(self.rules_path)
        except RulesConfigError as exc:
            QMessageBox.critical(self, "Errore Regole", str(exc))
            return None

    def _clear_tables(self) -> None:
        for tbl in (self.tbl_summary, self.tbl_findings, self.tbl_changes):
            tbl.setRowCount(0)
        for lbl in self._kpi_labels.values():
            lbl.setText("0")

    def _set_busy(self, busy: bool, msg: str = "") -> None:
        self.is_busy = busy
        self.btn_analyze.setEnabled(not busy)
        self.btn_repair.setEnabled(not busy)
        self.btn_cancel.setEnabled(busy)
        if busy:
            self.btn_export.setEnabled(False)
            self.progress.setValue(0)
        if msg:
            self.lbl_status.setText(msg)

    def start_analyze(self) -> bool:
        if self.is_busy or not self.discovered_files:
            return False
        rules = self._load_active_rules()
        if rules is None:
            return False
        self._clear_tables()
        self.last_analyses = []
        self._set_busy(True, "Analisi in corso…")
        self._worker.start_analyze(list(self.discovered_files), rules)
        return True

    def start_repair(self, *, use_com: bool = True) -> bool:
        if self.is_busy or not self.discovered_files:
            return False
        rules = self._load_active_rules()
        if rules is None:
            return False
        self._clear_tables()
        self.last_summary = None
        self._cancel_event.clear()
        self._set_busy(True, "Correzione e validazione indipendente in corso…")
        self._worker.start_repair(
            inputs=list(self.discovered_files),
            output_dir=self.output_dir,
            rules=rules,
            use_com=use_com,
            cancel_event=self._cancel_event,
        )
        return True

    def cancel_processing(self) -> None:
        if self.is_busy:
            self._cancel_event.set()
            self.lbl_status.setText("Annullamento richiesto…")

    def export_report(
        self, *, target_dir: Path | None = None, interactive: bool = False
    ) -> tuple[Path, Path] | None:
        if self.last_summary is None:
            return None
        md_path, json_path = export_reports(self.last_summary, output_dir=target_dir)
        if interactive:
            QMessageBox.information(
                self, "Report esportato", f"Salvati:\n- {md_path}\n- {json_path}"
            )
        return md_path, json_path

    def _on_analyze_item(
        self, idx: int, total: int, an: AnalysisResult, pl: CorrectionPlan
    ) -> None:
        self.last_analyses.append((an, pl))
        self.progress.setValue(int(idx / total * 100) if total else 100)
        self._kpi_labels["analizzati"].setText(str(idx))
        if pl.manual_review_findings or pl.blocked_reason:
            cur = int(self._kpi_labels["revisione"].text())
            self._kpi_labels["revisione"].setText(str(cur + 1))

        stato = (
            "ERRORE"
            if pl.blocked_reason
            else ("REVISIONE_MANUALE" if pl.manual_review_findings else "PRONTO")
        )
        self._append_row(
            self.tbl_summary,
            [
                an.path.name,
                stato,
                str(len(an.findings)),
                str(len(pl.planned_fixes)),
                "0",
                f"{an.elapsed_seconds:.2f}s",
                pl.blocked_reason or "Analisi completata",
            ],
            status_col=1,
        )
        for f in an.findings:
            self._append_row(
                self.tbl_findings,
                [
                    an.path.name,
                    f.kind.value,
                    f.severity.value,
                    f"{f.sheet}!{f.location}",
                    "Sì" if f.auto_fixable else "No",
                    f.proposed_action.value if f.proposed_action else "Manuale",
                    f.message,
                ],
            )

    def _on_analyze_done(self, results: list[tuple[AnalysisResult, CorrectionPlan]]) -> None:
        self.progress.setValue(100)
        self._set_busy(
            False,
            f"Analisi completata su {len(results)} workbook. Premi '2. Correggi e Valida'.",
        )

    def _on_repair_progress(
        self, idx: int, total: int, name: str, rep: WorkbookReport | None
    ) -> None:
        if rep is None:
            self.lbl_status.setText(f"Elaborazione ({idx + 1}/{total}): {name}")
            return
        self.progress.setValue(int(idx / total * 100) if total else 100)
        self._kpi_labels["analizzati"].setText(str(idx))
        key = {
            WorkbookStatus.VALIDATO: "validati",
            WorkbookStatus.GIA_CORRETTO: "gia_corretti",
            WorkbookStatus.REVISIONE_MANUALE: "revisione",
        }.get(rep.status, "errori")
        self._kpi_labels[key].setText(str(int(self._kpi_labels[key].text()) + 1))

        self._append_row(
            self.tbl_summary,
            [
                rep.source_path.name,
                rep.status.value,
                str(len(rep.findings)),
                str(len(rep.planned_fixes)),
                str(len(rep.applied_fixes)),
                f"{rep.elapsed_seconds:.2f}s",
                rep.validation.summary,
            ],
            status_col=1,
        )
        for f in rep.findings:
            self._append_row(
                self.tbl_findings,
                [
                    rep.source_path.name,
                    f.kind.value,
                    f.severity.value,
                    f"{f.sheet}!{f.location}",
                    "Sì" if f.auto_fixable else "No",
                    f.proposed_action.value if f.proposed_action else "Manuale",
                    f.message,
                ],
            )
        for ch in rep.changes:
            self._append_row(
                self.tbl_changes,
                [
                    rep.source_path.name,
                    f"{ch.sheet}!{ch.location}",
                    ch.action,
                    ch.before or "",
                    ch.after or "",
                    "Sì" if ch.validated else "No",
                ],
            )

    def _on_repair_done(self, summary: BatchSummary) -> None:
        self.last_summary = summary
        self.progress.setValue(100)
        self.btn_export.setEnabled(True)
        self._set_busy(
            False,
            f"Completato in {summary.elapsed_seconds:.2f}s — "
            f"Validati: {summary.count_by_status(WorkbookStatus.VALIDATO)}, "
            f"Già corretti: {summary.count_by_status(WorkbookStatus.GIA_CORRETTO)}.",
        )

    def _on_worker_error(self, err: str) -> None:
        self._set_busy(False, f"Errore: {err}")
        QMessageBox.critical(self, "Errore Riparazione", err)

    def _append_row(
        self, tbl: QTableWidget, values: list[str], *, status_col: int | None = None
    ) -> None:
        r = tbl.rowCount()
        tbl.insertRow(r)
        for c, val in enumerate(values):
            item = QTableWidgetItem(val)
            if c == status_col:
                if val in (WorkbookStatus.VALIDATO.value, "PRONTO"):
                    item.setForeground(QColor(self._palette.success))
                elif val == WorkbookStatus.GIA_CORRETTO.value:
                    item.setForeground(QColor(self._palette.info))
                elif val == WorkbookStatus.REVISIONE_MANUALE.value:
                    item.setForeground(QColor(self._palette.warning))
                else:
                    item.setForeground(QColor(self._palette.error))
            tbl.setItem(r, c, item)

    def _choose_files(self) -> None:
        chosen, _ = QFileDialog.getOpenFileNames(
            self,
            "Seleziona uno o più file Excel",
            "",
            "Workbook Excel (*.xlsx *.xlsm *.xls *.xlsb);;Tutti i file (*.*)",
        )
        if chosen:
            self.set_inputs([Path(p) for p in chosen])

    def _choose_folder(self) -> None:
        chosen = QFileDialog.getExistingDirectory(self, "Seleziona cartella file Excel")
        if chosen:
            self.set_inputs([Path(chosen)])

    def _choose_rules(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self, "Seleziona file regole JSON", "", "JSON (*.json);;Tutti i file (*.*)"
        )
        if chosen:
            self.set_rules_path(Path(chosen))

    def _open_output(self) -> None:
        self.output_dir.mkdir(parents=True, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(str(self.output_dir))  # noqa: S606

    def apply_theme(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.btn_open_out.setIcon(render_icon("folder_open", palette.text_secondary, 14))
        self.btn_export.setIcon(render_icon("download", palette.text_primary, 14))
