"""Conversational chat stream panel with welcome empty state and docked composer."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import QEvent, Qt, QTimer, Signal
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

from excelguard.ui.icons import render_icon, render_pixmap
from excelguard.ui.state import ChatMessage, Conversation
from excelguard.ui.theme import DARK_PALETTE, ThemePalette
from excelguard.ui.widgets.animations import fade_in_widget
from excelguard.ui.widgets.composer import ComposerWidget
from excelguard.ui.widgets.progress_card import ProgressCard
from excelguard.ui.widgets.result_card import ResultCard

_STARTER_PROMPTS = (
    (
        "Riconcilia due fogli o workbook",
        "Confronta i due fogli per chiave e calcola differenza, scostamento % e "
        "totale generale con formule Excel.",
    ),
    (
        "Riepilogo mensile con formule live",
        "Crea un foglio Riepilogo ordinato per mese (YYYY-MM) con conteggi, somme e "
        "riga Totale generale con formule SUM.",
    ),
    (
        "Filtra, pulisci e formatta tabella",
        "Estrai le righe valide nel foglio Dettaglio formattato con intestazione "
        "bloccata, filtro automatico e totali.",
    ),
)


class _UserBubble(QFrame):
    def __init__(self, text: str, attachments: list[str], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("UserBubble")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 10, 14, 10)
        lay.setSpacing(6)

        if attachments:
            att_row = QHBoxLayout()
            att_row.setSpacing(6)
            for name in attachments[:5]:
                pill = QLabel(name)
                pill.setObjectName("BadgeNeutral")
                att_row.addWidget(pill)
            att_row.addStretch(1)
            lay.addLayout(att_row)

        lbl = QLabel(text)
        lbl.setWordWrap(True)
        lbl.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        lay.addWidget(lbl)


class ChatPanel(QWidget):
    """Left conversational pane containing message stream and docked composer."""

    preview_requested = Signal(Path, str)
    open_excel_requested = Signal(Path)
    open_folder_requested = Signal(Path)
    use_as_input_requested = Signal(Path)
    save_workflow_requested = Signal(dict)
    status_notice = Signal(str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._palette = DARK_PALETTE
        self._cards: list[QWidget] = []
        self._active_progress: ProgressCard | None = None
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(16, 12, 16, 12)
        root.setSpacing(10)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)

        self.stream_host = QWidget()
        self.stream_host.setMinimumWidth(0)
        self.stream_layout = QVBoxLayout(self.stream_host)
        self.stream_layout.setContentsMargins(4, 4, 6, 8)
        self.stream_layout.setSpacing(12)

        self.composer = ComposerWidget(self)

        # Welcome Empty State
        self.welcome = self._build_welcome_state()
        self.stream_layout.addWidget(self.welcome)
        self.stream_layout.addStretch(1)

        self.scroll.setWidget(self.stream_host)
        self.scroll.viewport().installEventFilter(self)
        root.addWidget(self.scroll, 1)

        root.addWidget(self.composer)

    def eventFilter(self, watched: Any, event: QEvent) -> bool:
        if watched is self.scroll.viewport() and event.type() == QEvent.Type.Resize:
            vw = self.scroll.viewport().width()
            if vw > 100:
                self.stream_host.setMaximumWidth(vw)
        return super().eventFilter(watched, event)

    def resizeEvent(self, event: Any) -> None:
        super().resizeEvent(event)
        vw = self.scroll.viewport().width()
        if vw > 100:
            self.stream_host.setMaximumWidth(vw)

    def _build_welcome_state(self) -> QWidget:
        wrap = QWidget()
        lay = QVBoxLayout(wrap)
        lay.setContentsMargins(16, 26, 16, 12)
        lay.setSpacing(14)
        lay.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignHCenter)

        self.welcome_icon = QLabel()
        self.welcome_icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(self.welcome_icon)

        title = QLabel("Cosa vuoi elaborare nei tuoi fogli Excel?")
        title.setObjectName("HeroTitle")
        title.setWordWrap(True)
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(title)

        sub = QLabel(
            "I file originali restano sul tuo PC e protetti da SHA-256.\n"
            "ExcelGuard genera script Python verificati in sandbox e ricalcola le formule."
        )
        sub.setObjectName("HeroSubtitle")
        sub.setWordWrap(True)
        sub.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(sub)

        # Tactile Drag & Drop Zone
        self.drop_zone = QFrame()
        self.drop_zone.setObjectName("WelcomeDropZone")
        self.drop_zone.setMaximumWidth(540)
        self.drop_zone.setSizePolicy(
            QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred
        )
        dz_lay = QHBoxLayout(self.drop_zone)
        dz_lay.setContentsMargins(16, 14, 16, 14)
        dz_lay.setSpacing(12)

        self.dz_icon = QLabel()
        dz_lay.addWidget(self.dz_icon)

        dz_text = QVBoxLayout()
        dz_text.setSpacing(2)
        dz_t1 = QLabel("Trascina qui i tuoi file Excel o documenti")
        dz_t1.setObjectName("TitleLabel")
        dz_t1.setWordWrap(True)
        dz_t2 = QLabel("Supporta .xlsx, .xlsm e allegati .pdf, .docx, .txt, .md")
        dz_t2.setObjectName("MutedLabel")
        dz_t2.setWordWrap(True)
        dz_text.addWidget(dz_t1)
        dz_text.addWidget(dz_t2)
        dz_lay.addLayout(dz_text, 1)

        self.btn_welcome_browse = QPushButton("Seleziona…")
        self.btn_welcome_browse.setObjectName("PrimaryBtn")
        self.btn_welcome_browse.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_welcome_browse.clicked.connect(self.composer.add_excel_requested.emit)
        dz_lay.addWidget(self.btn_welcome_browse)
        lay.addWidget(self.drop_zone)

        # Starter prompt chips
        chips_box = QWidget()
        chips_box.setMaximumWidth(540)
        chips_box.setSizePolicy(
            QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred
        )
        chips_lay = QVBoxLayout(chips_box)
        chips_lay.setContentsMargins(0, 4, 0, 0)
        chips_lay.setSpacing(6)
        lbl_ex = QLabel("ESEMPI RAPIDI")
        lbl_ex.setObjectName("SectionTitle")
        chips_lay.addWidget(lbl_ex)

        self.starter_buttons: list[QPushButton] = []
        for title_txt, prompt_txt in _STARTER_PROMPTS:
            btn = QPushButton(f"{title_txt} — {prompt_txt[:34]}…")
            btn.setObjectName("StarterChip")
            btn.setToolTip(prompt_txt)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.clicked.connect(lambda _c=False, t=prompt_txt: self.composer.set_text(t))
            chips_lay.addWidget(btn)
            self.starter_buttons.append(btn)

        lay.addWidget(chips_box)
        return wrap

    def load_conversation(self, conv: Conversation) -> None:
        self._clear_stream()
        has_messages = bool(conv.messages)
        self.welcome.setVisible(not has_messages)
        self.composer.set_followup_mode(has_messages)

        for msg in conv.messages:
            if msg.role == "user":
                self._insert_card(_UserBubble(msg.text, msg.attachments), animate=False)
            elif msg.result_snapshot:
                card = self._build_result_card(msg.result_snapshot)
                self._insert_card(card, animate=False)
        self._scroll_to_bottom()

    def append_user_message(self, msg: ChatMessage) -> None:
        self.welcome.setVisible(False)
        self.composer.set_followup_mode(True)
        self._insert_card(_UserBubble(msg.text, msg.attachments), animate=True)
        self._scroll_to_bottom()

    def start_progress(self, provider_label: str, model: str) -> ProgressCard:
        self.stop_progress()
        self.welcome.setVisible(False)
        card = ProgressCard(provider_label, model)
        card.apply_theme(self._palette)
        self._active_progress = card
        self._insert_card(card, animate=True)
        self._scroll_to_bottom()
        return card

    def update_progress(self, msg: str) -> None:
        if self._active_progress is not None:
            self._active_progress.update_message(msg)

    def stop_progress(self) -> None:
        if self._active_progress is not None:
            self._active_progress.stop()
            self._active_progress.setParent(None)
            self._active_progress.deleteLater()
            if self._active_progress in self._cards:
                self._cards.remove(self._active_progress)
            self._active_progress = None

    def append_result_snapshot(self, snapshot: dict[str, Any]) -> ResultCard:
        self.stop_progress()
        self.welcome.setVisible(False)
        card = self._build_result_card(snapshot)
        self._insert_card(card, animate=True)
        self._scroll_to_bottom()
        return card

    def result_cards(self) -> list[ResultCard]:
        return [c for c in self._cards if isinstance(c, ResultCard)]

    def _build_result_card(self, snapshot: dict[str, Any]) -> ResultCard:
        card = ResultCard(snapshot)
        card.apply_theme(self._palette)
        card.preview_requested.connect(self.preview_requested.emit)
        card.open_excel_requested.connect(self.open_excel_requested.emit)
        card.open_folder_requested.connect(self.open_folder_requested.emit)
        card.use_as_input_requested.connect(self.use_as_input_requested.emit)
        card.save_workflow_requested.connect(self.save_workflow_requested.emit)
        card.status_notice.connect(self.status_notice.emit)
        return card

    def _insert_card(self, widget: QWidget, *, animate: bool) -> None:
        stretch_idx = max(0, self.stream_layout.count() - 1)
        self.stream_layout.insertWidget(stretch_idx, widget)
        self._cards.append(widget)
        if animate:
            fade_in_widget(widget)

    def _clear_stream(self) -> None:
        self.stop_progress()
        for card in self._cards:
            card.hide()
            card.setParent(None)
            card.deleteLater()
        self._cards.clear()

    def _scroll_to_bottom(self) -> None:
        QTimer.singleShot(
            20,
            lambda: self.scroll.verticalScrollBar().setValue(
                self.scroll.verticalScrollBar().maximum()
            ),
        )

    def apply_theme(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.welcome_icon.setPixmap(render_pixmap("logo", palette.accent, 38))
        self.dz_icon.setPixmap(render_pixmap("upload", palette.accent, 26))
        for btn in self.starter_buttons:
            btn.setIcon(render_icon("sparkles", palette.accent, 14))
        self.composer.apply_theme(palette)
        if self._active_progress is not None:
            self._active_progress.apply_theme(palette)
        for card in self._cards:
            if isinstance(card, ResultCard):
                card.apply_theme(palette)
