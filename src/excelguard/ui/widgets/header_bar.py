"""Clean top header bar with provider selector, auth status, and privacy shield."""

from __future__ import annotations

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QButtonGroup,
    QComboBox,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QSizePolicy,
    QWidget,
)

from excelguard.copilot.llm_providers import ProviderKind, is_external_provider
from excelguard.copilot.privacy import Disclosure
from excelguard.ui.backend_bridge import PROVIDER_CHOICES, get_provider_choice
from excelguard.ui.icons import render_icon
from excelguard.ui.theme import DARK_PALETTE, ThemePalette


class HeaderBar(QWidget):
    """Minimalist 52px header bar surfacing provider, auth, privacy, and layout."""

    sidebar_toggle_requested = Signal()
    provider_changed = Signal(str)
    model_changed = Signal(str)
    verify_auth_requested = Signal()
    privacy_clicked = Signal()
    layout_mode_changed = Signal(str)  # "split" | "chat" | "preview"
    theme_toggle_requested = Signal()
    settings_requested = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("HeaderBar")
        self.setFixedHeight(54)
        self._palette = DARK_PALETTE
        self._updating_combos = False
        self._build_ui()

    def _build_ui(self) -> None:
        lay = QHBoxLayout(self)
        lay.setContentsMargins(12, 8, 12, 8)
        lay.setSpacing(8)

        self.btn_sidebar = QPushButton()
        self.btn_sidebar.setObjectName("IconBtn")
        self.btn_sidebar.setFixedSize(32, 32)
        self.btn_sidebar.setToolTip("Mostra/nascondi barra laterale (Ctrl+B)")
        self.btn_sidebar.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_sidebar.clicked.connect(self.sidebar_toggle_requested.emit)
        lay.addWidget(self.btn_sidebar)

        self.lbl_title = QLabel("Nuova conversazione")
        self.lbl_title.setObjectName("TitleLabel")
        self.lbl_title.setMaximumWidth(185)
        self.lbl_title.setSizePolicy(
            QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred
        )
        lay.addWidget(self.lbl_title)

        lay.addStretch(1)

        # Provider selector (Codex first!)
        lbl_ai = QLabel("AI:")
        lbl_ai.setObjectName("MutedLabel")
        lay.addWidget(lbl_ai)

        self.combo_provider = QComboBox()
        self.combo_provider.setMinimumWidth(148)
        for choice in PROVIDER_CHOICES:
            self.combo_provider.addItem(choice.label, choice.kind.value)
        self.combo_provider.currentIndexChanged.connect(self._on_provider_idx_changed)
        lay.addWidget(self.combo_provider)

        self.combo_model = QComboBox()
        self.combo_model.setEditable(True)
        self.combo_model.setMinimumWidth(148)
        self.combo_model.setMaximumWidth(185)
        self.combo_model.currentTextChanged.connect(self._on_model_text_changed)
        lay.addWidget(self.combo_model)

        # Auth / Runtime status pill (clickable to verify Codex / Ollama)
        self.btn_auth = QPushButton("Verifica")
        self.btn_auth.setObjectName("PillBtn")
        self.btn_auth.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_auth.setToolTip("Verifica autenticazione e quota del provider")
        self.btn_auth.clicked.connect(self.verify_auth_requested.emit)
        lay.addWidget(self.btn_auth)

        # Privacy status pill (clickable to open privacy settings)
        self.btn_privacy = QPushButton(Disclosure.SCHEMA.value)
        self.btn_privacy.setObjectName("PillBtn")
        self.btn_privacy.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_privacy.setToolTip(
            "Livello protezione privacy attivo. Clicca per configurare."
        )
        self.btn_privacy.clicked.connect(self.privacy_clicked.emit)
        lay.addWidget(self.btn_privacy)

        # Layout mode pills
        self.btn_lay_split = QPushButton("Diviso")
        self.btn_lay_chat = QPushButton("Chat")
        self.btn_lay_sheet = QPushButton("Foglio")
        lay_grp = QButtonGroup(self)
        lay_grp.setExclusive(True)
        for btn, mode in (
            (self.btn_lay_split, "split"),
            (self.btn_lay_chat, "chat"),
            (self.btn_lay_sheet, "preview"),
        ):
            btn.setObjectName("PillBtn")
            btn.setCheckable(True)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            lay_grp.addButton(btn)
            btn.clicked.connect(lambda _c=False, m=mode: self.layout_mode_changed.emit(m))
            lay.addWidget(btn)
        self.btn_lay_split.setChecked(True)

        self.btn_theme = QPushButton()
        self.btn_theme.setObjectName("IconBtn")
        self.btn_theme.setFixedSize(32, 32)
        self.btn_theme.setToolTip("Cambia tema Chiaro/Scuro (Ctrl+Shift+T)")
        self.btn_theme.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_theme.clicked.connect(self.theme_toggle_requested.emit)
        lay.addWidget(self.btn_theme)

        self.btn_settings = QPushButton()
        self.btn_settings.setObjectName("IconBtn")
        self.btn_settings.setFixedSize(32, 32)
        self.btn_settings.setToolTip("Impostazioni avanzate (Ctrl+,)")
        self.btn_settings.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_settings.clicked.connect(self.settings_requested.emit)
        lay.addWidget(self.btn_settings)

    def set_conversation_title(self, title: str) -> None:
        clean = title.strip() or "Nuova conversazione"
        self.lbl_title.setText(clean[:24] + ("…" if len(clean) > 24 else ""))
        self.lbl_title.setToolTip(clean)

    def set_provider_and_model(
        self, provider: ProviderKind | str, model: str, models: tuple[str, ...] | None = None
    ) -> None:
        choice = get_provider_choice(provider)
        self._updating_combos = True
        try:
            idx = self.combo_provider.findData(choice.kind.value)
            if idx >= 0:
                self.combo_provider.setCurrentIndex(idx)
            items = list(models or choice.fallback_models)
            chosen_model = model or choice.default_model
            if chosen_model and chosen_model not in items:
                items.insert(0, chosen_model)
            self.combo_model.clear()
            self.combo_model.addItems(items)
            self.combo_model.setEditable(choice.kind != ProviderKind.GROQ)
            self.combo_model.setCurrentText(chosen_model)
        finally:
            self._updating_combos = False

    def set_auth_status(self, ready: bool | None, text: str, tooltip: str = "") -> None:
        self.btn_auth.setText(text)
        if tooltip:
            self.btn_auth.setToolTip(tooltip)
        if ready is True:
            icon = render_icon("check_circle", self._palette.success, 13)
        elif ready is False:
            icon = render_icon("alert_triangle", self._palette.warning, 13)
        else:
            icon = render_icon("refresh", self._palette.text_secondary, 13)
        self.btn_auth.setIcon(icon)

    def set_privacy_status(
        self, provider: ProviderKind | str, base_url: str, disclosure: str
    ) -> None:
        choice = get_provider_choice(provider)
        external = is_external_provider(choice.kind, base_url)
        if not external:
            self.btn_privacy.setText("100% Offline")
            self.btn_privacy.setIcon(render_icon("lock", self._palette.success, 13))
        else:
            self.btn_privacy.setText(f"Shield · {disclosure}")
            self.btn_privacy.setIcon(render_icon("shield", self._palette.accent, 13))

    def set_layout_mode(self, mode: str) -> None:
        self.btn_lay_split.setChecked(mode == "split")
        self.btn_lay_chat.setChecked(mode == "chat")
        self.btn_lay_sheet.setChecked(mode == "preview")

    def current_provider(self) -> ProviderKind:
        val = self.combo_provider.currentData()
        return get_provider_choice(str(val or ProviderKind.CODEX.value)).kind

    def current_model(self) -> str:
        return self.combo_model.currentText().strip()

    def _on_provider_idx_changed(self, _idx: int) -> None:
        if self._updating_combos:
            return
        self.provider_changed.emit(str(self.combo_provider.currentData()))

    def _on_model_text_changed(self, text: str) -> None:
        if self._updating_combos:
            return
        self.model_changed.emit(text.strip())

    def apply_theme(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.btn_sidebar.setIcon(render_icon("sidebar", palette.text_secondary, 16))
        self.btn_theme.setIcon(
            render_icon("sun" if palette.mode == "dark" else "moon", palette.text_secondary, 16)
        )
        self.btn_settings.setIcon(render_icon("settings", palette.text_secondary, 16))
        self.btn_auth.setIcon(render_icon("refresh", palette.text_secondary, 13))
        self.btn_privacy.setIcon(render_icon("shield", palette.accent, 13))
