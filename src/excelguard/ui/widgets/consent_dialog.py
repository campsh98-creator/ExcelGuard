"""Privacy-gated consent modal displaying the sanitized outbound payload."""

from __future__ import annotations

import json

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPlainTextEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from excelguard.ui.icons import render_icon, render_pixmap
from excelguard.ui.theme import (
    DARK_PALETTE,
    ThemePalette,
    apply_windows_titlebar_theme,
    build_stylesheet,
)


class OnlineConsentDialog(QDialog):
    """Explicit 1-click consent dialog inspecting pseudonymized outbound payload."""

    def __init__(
        self,
        summary: str,
        payload: str,
        *,
        palette: ThemePalette = DARK_PALETTE,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setObjectName("assistant_online_consent")
        self.setWindowTitle("Conferma invio AI")
        self.setModal(True)
        self.resize(680, 420)
        self._palette = palette
        self._payload_shown = False

        self.setStyleSheet(build_stylesheet(palette))
        apply_windows_titlebar_theme(self, palette.mode == "dark")
        self._build_ui(summary, payload)

    def _build_ui(self, summary: str, payload: str) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 16, 18, 16)
        root.setSpacing(12)

        banner = QFrame()
        banner.setObjectName("ConsentBanner")
        b_lay = QHBoxLayout(banner)
        b_lay.setContentsMargins(14, 12, 14, 12)
        b_lay.setSpacing(12)

        icon_lbl = QLabel()
        icon_lbl.setPixmap(render_pixmap("shield", self._palette.accent, 28))
        b_lay.addWidget(icon_lbl, 0, Qt.AlignmentFlag.AlignTop)

        txt_col = QVBoxLayout()
        txt_col.setSpacing(4)
        lbl_sum = QLabel(summary)
        lbl_sum.setObjectName("TitleLabel")
        lbl_sum.setWordWrap(True)
        txt_col.addWidget(lbl_sum)

        lbl_note = QLabel(
            "I file Excel originali restano sul tuo PC. File, fogli e intestazioni sono "
            "pseudonimizzati in locale; il digest di verifica può includere numeri, date e formule."
        )
        lbl_note.setObjectName("MutedLabel")
        lbl_note.setWordWrap(True)
        txt_col.addWidget(lbl_note)
        b_lay.addLayout(txt_col, 1)
        root.addWidget(banner)

        pretty = payload
        try:
            pretty = json.dumps(json.loads(payload), indent=2, ensure_ascii=False)
        except ValueError:
            pass

        self.payload_view = QPlainTextEdit()
        self.payload_view.setObjectName("payload_view")
        self.payload_view.setReadOnly(True)
        self.payload_view.setPlainText(pretty)
        self.payload_view.setMinimumHeight(210)
        self.payload_view.setStyleSheet(
            f"background-color: {self._palette.code_bg}; "
            f"border: 1px solid {self._palette.border}; border-radius: 8px; "
            'font-family: "Cascadia Code", "Consolas", monospace; font-size: 12px;'
        )
        self.payload_view.setVisible(False)
        root.addWidget(self.payload_view, 1)

        btns = QHBoxLayout()
        btns.setSpacing(8)
        self.btn_toggle_payload = QPushButton("Mostra payload sanificato")
        self.btn_toggle_payload.setObjectName("GhostBtn")
        self.btn_toggle_payload.setIcon(render_icon("code", self._palette.text_secondary, 14))
        self.btn_toggle_payload.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_toggle_payload.clicked.connect(self._toggle_payload)
        btns.addWidget(self.btn_toggle_payload)
        btns.addStretch(1)

        self.btn_cancel = QPushButton("Annulla")
        self.btn_cancel.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_cancel.clicked.connect(self.reject)
        btns.addWidget(self.btn_cancel)

        self.btn_approve = QPushButton("Autorizzo e invia")
        self.btn_approve.setObjectName("approve_btn")
        self.btn_approve.setStyleSheet(
            f"background-color: {self._palette.accent}; color: #FFFFFF; "
            f"border: 1px solid {self._palette.accent}; border-radius: 8px; "
            "padding: 7px 14px; font-weight: 600;"
        )
        self.btn_approve.setIcon(render_icon("shield", "#FFFFFF", 14))
        self.btn_approve.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_approve.clicked.connect(self.accept)
        btns.addWidget(self.btn_approve)

        root.addLayout(btns)

    def _toggle_payload(self) -> None:
        self._payload_shown = not self._payload_shown
        self.payload_view.setVisible(self._payload_shown)
        self.btn_toggle_payload.setText(
            "Nascondi payload sanificato"
            if self._payload_shown
            else "Mostra payload sanificato"
        )
