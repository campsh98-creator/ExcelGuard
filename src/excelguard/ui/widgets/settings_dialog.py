"""Separated Advanced Settings modal for Provider/Auth, Privacy, Output, and Theme."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from excelguard.copilot.llm_providers import (
    OPENAI_COMPAT_PRESETS,
    ProviderKind,
    save_provider_api_key,
)
from excelguard.copilot.privacy import Disclosure, PrivacyError
from excelguard.ui.backend_bridge import PROVIDER_CHOICES, get_provider_choice
from excelguard.ui.icons import render_icon
from excelguard.ui.state import UIPreferences
from excelguard.ui.theme import (
    DARK_PALETTE,
    ThemeMode,
    ThemePalette,
    apply_windows_titlebar_theme,
    build_stylesheet,
)


class AdvancedSettingsDialog(QDialog):
    """Clean left-nav settings modal keeping advanced knobs out of the main canvas."""

    probe_requested = Signal(str, str)  # provider_value, compat_url

    def __init__(
        self,
        prefs: UIPreferences,
        *,
        workflows_dir: Path,
        palette: ThemePalette = DARK_PALETTE,
        initial_tab: int = 0,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Impostazioni avanzate — ExcelGuard")
        self.setModal(True)
        self.resize(760, 500)
        self._prefs = UIPreferences(**vars(prefs))
        self._workflows_dir = workflows_dir
        self._palette = palette

        self.setStyleSheet(build_stylesheet(palette))
        apply_windows_titlebar_theme(self, palette.mode == "dark")
        self._build_ui(initial_tab)

    def _build_ui(self, initial_tab: int) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(16, 16, 16, 14)
        root.setSpacing(12)

        body = QHBoxLayout()
        body.setSpacing(14)

        # Left nav rail
        nav = QFrame()
        nav.setObjectName("Card")
        nav.setFixedWidth(185)
        nav_lay = QVBoxLayout(nav)
        nav_lay.setContentsMargins(8, 10, 8, 10)
        nav_lay.setSpacing(4)

        self._nav_grp = QButtonGroup(self)
        self._nav_grp.setExclusive(True)
        for idx, (label, icon) in enumerate(
            [
                ("Provider && Auth", "key"),
                ("Privacy Shield", "shield"),
                ("Esecuzione && Output", "folder_open"),
                ("Aspetto", "sun"),
            ]
        ):
            btn = QPushButton(label)
            btn.setObjectName("SidebarNavBtn")
            btn.setStyleSheet("text-align: left; padding: 8px 10px;")
            btn.setIcon(render_icon(icon, self._palette.text_secondary, 14))
            btn.setCheckable(True)
            btn.setChecked(idx == initial_tab)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            self._nav_grp.addButton(btn, idx)
            nav_lay.addWidget(btn)
        nav_lay.addStretch(1)
        body.addWidget(nav)

        self.stack = QStackedWidget()
        self.stack.addWidget(self._build_provider_page())
        self.stack.addWidget(self._build_privacy_page())
        self.stack.addWidget(self._build_output_page())
        self.stack.addWidget(self._build_appearance_page())
        self.stack.setCurrentIndex(initial_tab)
        self._nav_grp.idClicked.connect(self.stack.setCurrentIndex)
        body.addWidget(self.stack, 1)

        root.addLayout(body, 1)

        # Footer buttons
        foot = QHBoxLayout()
        foot.addStretch(1)
        btn_cancel = QPushButton("Annulla")
        btn_cancel.clicked.connect(self.reject)
        foot.addWidget(btn_cancel)

        self.btn_save = QPushButton("Salva impostazioni")
        self.btn_save.setObjectName("PrimaryBtn")
        self.btn_save.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_save.clicked.connect(self._on_save)
        foot.addWidget(self.btn_save)
        root.addLayout(foot)

    def _build_provider_page(self) -> QWidget:
        page = QFrame()
        page.setObjectName("Card")
        lay = QVBoxLayout(page)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(10)

        t = QLabel("Provider AI & Autenticazione")
        t.setObjectName("TitleLabel")
        lay.addWidget(t)

        # Active provider selector
        row_p = QHBoxLayout()
        row_p.addWidget(QLabel("Provider predefinito:"))
        self.combo_provider = QComboBox()
        for c in PROVIDER_CHOICES:
            self.combo_provider.addItem(f"{c.label} — {c.tagline}", c.kind.value)
        idx = self.combo_provider.findData(self._prefs.provider)
        if idx >= 0:
            self.combo_provider.setCurrentIndex(idx)
        self.combo_provider.currentIndexChanged.connect(self._on_provider_changed)
        row_p.addWidget(self.combo_provider, 1)
        lay.addLayout(row_p)

        # Model
        row_m = QHBoxLayout()
        row_m.addWidget(QLabel("Modello:"))
        self.combo_model = QComboBox()
        self.combo_model.setEditable(True)
        row_m.addWidget(self.combo_model, 1)
        self.btn_probe = QPushButton("Verifica runtime")
        self.btn_probe.clicked.connect(self._on_probe_clicked)
        row_m.addWidget(self.btn_probe)
        lay.addLayout(row_m)

        self.lbl_probe_status = QLabel("Premi 'Verifica runtime' per controllare Codex o Ollama.")
        self.lbl_probe_status.setObjectName("MutedLabel")
        self.lbl_probe_status.setWordWrap(True)
        lay.addWidget(self.lbl_probe_status)

        # OpenAI-compat preset + URL
        self.compat_box = QFrame()
        self.compat_box.setObjectName("DiagnosticsBox")
        c_lay = QVBoxLayout(self.compat_box)
        c_lay.setContentsMargins(10, 10, 10, 10)
        c_lay.setSpacing(6)
        c_lay.addWidget(QLabel("Configurazione endpoint OpenAI-compatibile:"))
        preset_row = QHBoxLayout()
        self.combo_preset = QComboBox()
        self.combo_preset.addItems(list(OPENAI_COMPAT_PRESETS.keys()))
        self.combo_preset.currentTextChanged.connect(self._apply_preset)
        preset_row.addWidget(self.combo_preset)
        self.edit_compat_url = QLineEdit(self._prefs.compat_url)
        self.edit_compat_url.setPlaceholderText("https://...")
        preset_row.addWidget(self.edit_compat_url, 1)
        c_lay.addLayout(preset_row)
        lay.addWidget(self.compat_box)

        # API key storage (Windows Credential Manager)
        key_box = QFrame()
        key_box.setObjectName("DiagnosticsBox")
        k_lay = QVBoxLayout(key_box)
        k_lay.setContentsMargins(10, 10, 10, 10)
        k_lay.setSpacing(6)
        k_lay.addWidget(
            QLabel("Chiave API (salvata in Gestione credenziali di Windows, non su file):")
        )
        k_row = QHBoxLayout()
        self.edit_api_key = QLineEdit()
        self.edit_api_key.setEchoMode(QLineEdit.EchoMode.Password)
        self.edit_api_key.setPlaceholderText("Inserisci chiave API Groq o OpenAI-compat…")
        k_row.addWidget(self.edit_api_key, 1)
        self.btn_save_key = QPushButton("Salva chiave")
        self.btn_save_key.clicked.connect(self._save_api_key)
        k_row.addWidget(self.btn_save_key)
        k_lay.addLayout(k_row)
        self.lbl_key_note = QLabel(
            "Nota: Codex usa l'account ChatGPT locale e Ollama è offline — "
            "nessuna chiave richiesta."
        )
        self.lbl_key_note.setObjectName("SubtleLabel")
        self.lbl_key_note.setWordWrap(True)
        k_lay.addWidget(self.lbl_key_note)
        lay.addWidget(key_box)

        lay.addStretch(1)
        self._on_provider_changed()
        self.combo_model.setCurrentText(self._prefs.model)
        return page

    def _build_privacy_page(self) -> QWidget:
        page = QFrame()
        page.setObjectName("Card")
        lay = QVBoxLayout(page)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(10)

        t = QLabel("Privacy Shield & Controllo Dati")
        t.setObjectName("TitleLabel")
        lay.addWidget(t)

        desc = QLabel(
            "I file Excel restano sul PC con controllo SHA-256 prima e dopo ogni run. "
            "Per i provider esterni (Codex, Groq, endpoint HTTPS) la schermatura locale "
            "pseudonimizza fogli, colonne e valori e blocca credenziali/PII."
        )
        desc.setObjectName("MutedLabel")
        desc.setWordWrap(True)
        lay.addWidget(desc)

        self._disc_radios: dict[str, QRadioButton] = {}
        for disc, explanation in (
            (
                Disclosure.SCHEMA,
                "Solo schema (consigliato): invia solo struttura colonne, tipi e "
                "istruzioni pseudonimizzate.",
            ),
            (
                Disclosure.SYNTHETIC,
                "Dati sintetici: aggiunge fino a 3 righe fittizie generate localmente.",
            ),
            (
                Disclosure.SAMPLE,
                "Campione pseudonimizzato: include fino a 3 righe pseudonimizzate "
                "(richiede autorizzazione).",
            ),
        ):
            rb = QRadioButton(explanation)
            rb.setChecked(self._prefs.disclosure == disc.value)
            self._disc_radios[disc.value] = rb
            lay.addWidget(rb)

        self.chk_sample = QCheckBox(
            "Autorizzo esplicitamente l'invio di un campione pseudonimizzato (max 3 righe)"
        )
        self.chk_sample.setChecked(self._prefs.authorize_sample)
        lay.addWidget(self.chk_sample)
        lay.addStretch(1)
        return page

    def _build_output_page(self) -> QWidget:
        page = QFrame()
        page.setObjectName("Card")
        lay = QVBoxLayout(page)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(10)

        t = QLabel("Esecuzione & Cartelle Output")
        t.setObjectName("TitleLabel")
        lay.addWidget(t)

        out_row = QHBoxLayout()
        self.edit_output_dir = QLineEdit(self._prefs.output_dir)
        out_row.addWidget(QLabel("Cartella Output:"))
        out_row.addWidget(self.edit_output_dir, 1)
        btn_browse = QPushButton("Sfoglia…")
        btn_browse.clicked.connect(self._browse_output)
        out_row.addWidget(btn_browse)
        lay.addLayout(out_row)

        wf_lbl = QLabel(f"Cartella Workflow & Cache: {self._workflows_dir}")
        wf_lbl.setObjectName("MutedLabel")
        wf_lbl.setWordWrap(True)
        lay.addWidget(wf_lbl)

        self.chk_use_com = QCheckBox(
            "Ricalcola automaticamente formule con Microsoft Excel COM (consigliato su Windows)"
        )
        self.chk_use_com.setChecked(self._prefs.use_com)
        lay.addWidget(self.chk_use_com)

        self.chk_overwrite = QCheckBox("Sovrascrivi file di output con lo stesso nome")
        self.chk_overwrite.setChecked(self._prefs.overwrite)
        lay.addWidget(self.chk_overwrite)
        lay.addStretch(1)
        return page

    def _build_appearance_page(self) -> QWidget:
        page = QFrame()
        page.setObjectName("Card")
        lay = QVBoxLayout(page)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(10)

        t = QLabel("Aspetto & Tema")
        t.setObjectName("TitleLabel")
        lay.addWidget(t)

        self.rb_dark = QRadioButton("Obsidian Dark — Scuro professionale ad alto contrasto")
        self.rb_light = QRadioButton("Studio Light — Chiaro luminoso ad alta leggibilità")
        self.rb_dark.setChecked(self._prefs.theme != ThemeMode.LIGHT)
        self.rb_light.setChecked(self._prefs.theme == ThemeMode.LIGHT)
        lay.addWidget(self.rb_dark)
        lay.addWidget(self.rb_light)
        lay.addStretch(1)
        return page

    def _on_provider_changed(self) -> None:
        val = str(self.combo_provider.currentData())
        choice = get_provider_choice(val)
        self.combo_model.clear()
        self.combo_model.addItems(list(choice.fallback_models))
        self.combo_model.setCurrentText(choice.default_model)
        self.combo_model.setEditable(choice.kind != ProviderKind.GROQ)
        self.compat_box.setVisible(choice.kind == ProviderKind.OPENAI_COMPAT)
        self.edit_api_key.setEnabled(choice.requires_api_key)
        self.btn_save_key.setEnabled(choice.requires_api_key)

    def _apply_preset(self, name: str) -> None:
        preset = OPENAI_COMPAT_PRESETS.get(name)
        if preset:
            self.edit_compat_url.setText(preset[0])
            self.combo_model.setCurrentText(preset[1])

    def _save_api_key(self) -> None:
        val = str(self.combo_provider.currentData())
        choice = get_provider_choice(val)
        secret = self.edit_api_key.text().strip()
        if not secret:
            QMessageBox.warning(self, "Chiave API", "Inserisci una chiave API valida.")
            return
        try:
            save_provider_api_key(choice.kind, secret)
        except PrivacyError as exc:
            QMessageBox.critical(self, "Errore credenziali", str(exc))
            return
        self.edit_api_key.clear()
        self.lbl_probe_status.setText("Chiave API salvata in Gestione credenziali di Windows.")

    def _on_probe_clicked(self) -> None:
        val = str(self.combo_provider.currentData())
        self.lbl_probe_status.setText("Verifica runtime in corso…")
        self.probe_requested.emit(val, self.edit_compat_url.text().strip())

    def set_probe_result(self, detail: str, models: tuple[str, ...]) -> None:
        self.lbl_probe_status.setText(detail)
        if models:
            cur = self.combo_model.currentText()
            self.combo_model.clear()
            self.combo_model.addItems(list(models))
            self.combo_model.setCurrentText(cur if cur in models else models[0])

    def _browse_output(self) -> None:
        chosen = QFileDialog.getExistingDirectory(
            self, "Seleziona cartella output", self.edit_output_dir.text()
        )
        if chosen:
            self.edit_output_dir.setText(chosen)

    def _on_save(self) -> None:
        self._prefs.provider = str(self.combo_provider.currentData())
        self._prefs.model = self.combo_model.currentText().strip()
        self._prefs.compat_url = self.edit_compat_url.text().strip()
        for disc_val, rb in self._disc_radios.items():
            if rb.isChecked():
                self._prefs.disclosure = disc_val
                break
        self._prefs.authorize_sample = self.chk_sample.isChecked()
        self._prefs.output_dir = self.edit_output_dir.text().strip()
        self._prefs.use_com = self.chk_use_com.isChecked()
        self._prefs.overwrite = self.chk_overwrite.isChecked()
        self._prefs.theme = (
            ThemeMode.LIGHT.value if self.rb_light.isChecked() else ThemeMode.DARK.value
        )
        self.accept()

    def updated_preferences(self) -> UIPreferences:
        return self._prefs
