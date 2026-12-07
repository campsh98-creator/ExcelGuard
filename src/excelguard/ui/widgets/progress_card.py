"""Live execution progress card with autonomous self-correction feedback."""

from __future__ import annotations

import re
import time

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QProgressBar,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from excelguard.ui.icons import render_icon
from excelguard.ui.theme import DARK_PALETTE, ThemePalette
from excelguard.ui.widgets.animations import PulsingDot

_ATTEMPT_RE = re.compile(r"Tentativo\s+(\d+)\s*/\s*(\d+)", re.IGNORECASE)

_STAGES = (
    ("hash", "SHA-256"),
    ("ai", "Generazione AI"),
    ("sandbox", "Sandbox"),
    ("com", "Excel COM"),
    ("verify", "Verifica"),
)


class ProgressCard(QFrame):
    """Conversational progress card shown while run_assistant executes."""

    cancel_requested = Signal()

    def __init__(
        self, provider_label: str, model: str, parent: QWidget | None = None
    ) -> None:
        super().__init__(parent)
        self.setObjectName("ProgressCard")
        self._palette = DARK_PALETTE
        self._start_ts = time.perf_counter()
        self._stage_labels: dict[str, QLabel] = {}

        self._timer = QTimer(self)
        self._timer.setInterval(120)
        self._timer.timeout.connect(self._update_elapsed)

        self._build_ui(provider_label, model)
        self.dot.start()
        self._timer.start()

    def _build_ui(self, provider_label: str, model: str) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(8)

        top = QHBoxLayout()
        top.setSpacing(8)
        self.dot = PulsingDot()
        top.addWidget(self.dot)

        self.lbl_headline = QLabel("Avvio elaborazione AI…")
        self.lbl_headline.setObjectName("TitleLabel")
        top.addWidget(self.lbl_headline, 1)

        self.lbl_retry_badge = QLabel("")
        self.lbl_retry_badge.setObjectName("BadgeWarning")
        self.lbl_retry_badge.setVisible(False)
        top.addWidget(self.lbl_retry_badge)

        self.lbl_provider = QLabel(f"{provider_label} · {model}")
        self.lbl_provider.setObjectName("BadgeNeutral")
        top.addWidget(self.lbl_provider)

        self.lbl_elapsed = QLabel("0.0s")
        self.lbl_elapsed.setObjectName("MutedLabel")
        top.addWidget(self.lbl_elapsed)

        self.btn_cancel = QPushButton("Annulla")
        self.btn_cancel.setObjectName("GhostBtn")
        self.btn_cancel.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_cancel.clicked.connect(self.cancel_requested.emit)
        top.addWidget(self.btn_cancel)
        root.addLayout(top)

        self.bar = QProgressBar()
        self.bar.setRange(0, 0)
        root.addWidget(self.bar)

        stages_row = QHBoxLayout()
        stages_row.setSpacing(6)
        for key, label in _STAGES:
            pill = QLabel(label)
            pill.setObjectName("BadgeNeutral")
            self._stage_labels[key] = pill
            stages_row.addWidget(pill)
        stages_row.addStretch(1)
        root.addLayout(stages_row)

    def update_message(self, msg: str) -> None:
        self.lbl_headline.setText(msg)
        m = _ATTEMPT_RE.search(msg)
        if m:
            attempt = int(m.group(1))
            total = int(m.group(2))
            if attempt > 1:
                self.lbl_retry_badge.setText(
                    f"Correzione autonoma · Tentativo {attempt}/{total}"
                )
                self.lbl_retry_badge.setVisible(True)

        low = msg.lower()
        active_key = "ai"
        if "sha-256" in low or "struttura" in low:
            active_key = "hash"
        elif "cache" in low or "sandbox" in low or "esecuzione" in low:
            active_key = "sandbox"
        elif "com" in low or "ricalcolo" in low:
            active_key = "com"
        elif "verifica" in low or "validazione" in low:
            active_key = "verify"
        self._highlight_stage(active_key)

    def _highlight_stage(self, active_key: str) -> None:
        seen_active = False
        for key, _ in _STAGES:
            lbl = self._stage_labels[key]
            if key == active_key:
                lbl.setObjectName("BadgeAccent")
                seen_active = True
            elif not seen_active:
                lbl.setObjectName("BadgeSuccess")
            else:
                lbl.setObjectName("BadgeNeutral")
            lbl.style().unpolish(lbl)
            lbl.style().polish(lbl)

    def _update_elapsed(self) -> None:
        elapsed = time.perf_counter() - self._start_ts
        self.lbl_elapsed.setText(f"{elapsed:.1f}s")

    def stop(self) -> None:
        self._timer.stop()
        self.dot.stop()

    def apply_theme(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.dot.set_color(palette.accent)
        self.btn_cancel.setIcon(render_icon("stop", palette.error, 13))
