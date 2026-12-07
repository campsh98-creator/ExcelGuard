"""Main window controller for the modern PySide6 ExcelGuard application."""

from __future__ import annotations

import os
import sys
import threading
import uuid
from pathlib import Path
from typing import Any
from zipfile import BadZipFile

import openpyxl
from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QDragEnterEvent, QDragLeaveEvent, QDropEvent, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QMainWindow,
    QMessageBox,
    QSplitter,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from excelguard import __version__
from excelguard.copilot.assistant import AssistantRunResult
from excelguard.copilot.assistant_workflows import (
    AssistantWorkflow,
    compute_schema_signature,
    list_assistant_workflows,
    load_assistant_workflow,
    save_assistant_workflow,
)
from excelguard.copilot.codex_provider import find_codex_executable
from excelguard.copilot.document_loader import (
    SUPPORTED_INSTRUCTION_EXTENSIONS,
    DocumentLoadError,
    load_instruction_document,
)
from excelguard.copilot.llm_providers import (
    ProviderKind,
    is_external_provider,
    resolve_api_key,
)
from excelguard.copilot.models import WorkbookProfile
from excelguard.copilot.privacy import Disclosure
from excelguard.copilot.profiler import profile_workbook
from excelguard.models import WorkbookStatus
from excelguard.ui.backend_bridge import (
    AssistantWorker,
    ProviderProbeWorker,
    build_llm_config,
    compute_effective_status,
    get_provider_choice,
    result_to_snapshot,
)
from excelguard.ui.state import (
    ChatMessage,
    Conversation,
    HistoryEntry,
    UIPreferences,
    UIStateStore,
)
from excelguard.ui.theme import (
    ThemeMode,
    ThemePalette,
    apply_windows_titlebar_theme,
    build_stylesheet,
    get_palette,
)
from excelguard.ui.widgets.chat_panel import ChatPanel
from excelguard.ui.widgets.consent_dialog import OnlineConsentDialog
from excelguard.ui.widgets.header_bar import HeaderBar
from excelguard.ui.widgets.repair_view import RepairAuditView
from excelguard.ui.widgets.settings_dialog import AdvancedSettingsDialog
from excelguard.ui.widgets.sidebar import SidebarWidget
from excelguard.ui.widgets.spreadsheet_preview import SpreadsheetPreviewPane

_EXCEL_EXTS = {".xlsx", ".xlsm"}


class ExcelGuardModernWindow(QMainWindow):
    """Premium conversational AI spreadsheet workspace built with PySide6."""

    consent_resolved = Signal(bool)

    def __init__(
        self,
        *,
        default_output_dir: Path | None = None,
        workflows_dir: Path | None = None,
        auto_probe: bool = False,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"ExcelGuard v{__version__} — AI Spreadsheet Studio")
        self.resize(1380, 860)
        self.setMinimumSize(940, 620)
        self.setAcceptDrops(True)

        self.workflows_dir = Path(workflows_dir or (Path.cwd() / "ExcelGuard_Workflows"))
        self._store = UIStateStore(self.workflows_dir / ".ui_state")
        self.prefs: UIPreferences = self._store.load_preferences()
        if default_output_dir is not None:
            self.output_dir = Path(default_output_dir)
        elif self.prefs.output_dir:
            self.output_dir = Path(self.prefs.output_dir)
        else:
            self.output_dir = Path.cwd() / "ExcelGuard_Copilot_Output"
        self.prefs.output_dir = str(self.output_dir)

        self._palette: ThemePalette = get_palette(self.prefs.theme)
        self._sidebar_user_override: bool | None = (
            self.prefs.sidebar_collapsed if self.prefs.sidebar_collapsed else None
        )

        # Runtime state
        self._run_id = 0
        self.is_busy = False
        self._cancel_event = threading.Event()
        self.workbooks: list[Path] = []
        self.profiles: list[WorkbookProfile] = []
        self.attached_doc_path: Path | None = None
        self.attached_doc_text: str = ""
        self._active_workflow: AssistantWorkflow | None = None
        self.last_result: AssistantRunResult | None = None
        self._last_snapshot: dict[str, Any] | None = None
        self._active_settings_dlg: AdvancedSettingsDialog | None = None
        self._consent_hook: Any = None  # Optional override for automated UI tests

        self.conversations: list[Conversation] = self._store.load_conversations()
        if not self.conversations:
            self.conversations = [Conversation(mode=self.prefs.mode)]
        self.active_conversation: Conversation = self.conversations[0]
        self.history: list[HistoryEntry] = self._store.load_history()

        # Async workers
        self._assistant_worker = AssistantWorker(self)
        self._assistant_worker.progress_changed.connect(self._on_worker_progress)
        self._assistant_worker.consent_requested.connect(self._on_consent_requested)
        self._assistant_worker.finished.connect(self._on_worker_finished)
        self._assistant_worker.failed.connect(self._on_worker_failed)

        self._probe_worker = ProviderProbeWorker(self)
        self._probe_worker.probed.connect(self._on_provider_probed)

        self._build_ui()
        self._bind_shortcuts()
        self.apply_theme(self.prefs.theme)
        self._sync_header_provider()
        self._load_conversation_into_ui(self.active_conversation)
        self._refresh_sidebar()

        if auto_probe:
            QTimer.singleShot(150, self.probe_active_provider)

    def _build_ui(self) -> None:
        central = QWidget()
        central.setObjectName("MainCanvas")
        self.setCentralWidget(central)

        root_h = QHBoxLayout(central)
        root_h.setContentsMargins(0, 0, 0, 0)
        root_h.setSpacing(0)

        # Left Sidebar
        self.sidebar = SidebarWidget(self)
        self.sidebar.new_conversation_requested.connect(self.new_conversation)
        self.sidebar.conversation_selected.connect(self.select_conversation)
        self.sidebar.conversation_deleted.connect(self.delete_conversation)
        self.sidebar.add_workbook_requested.connect(self._choose_workbooks)
        self.sidebar.attach_doc_requested.connect(self._choose_document)
        self.sidebar.workbook_removed.connect(self.remove_workbook)
        self.sidebar.doc_cleared.connect(self.clear_attached_document)
        self.sidebar.workflow_load_requested.connect(self.load_workflow_by_path)
        self.sidebar.history_selected.connect(self._on_history_selected)
        self.sidebar.workspace_mode_changed.connect(self._on_workspace_mode_changed)
        self.sidebar.settings_requested.connect(lambda: self.open_settings(0))
        self.sidebar.theme_toggle_requested.connect(self.toggle_theme)
        root_h.addWidget(self.sidebar)

        # Main Area (Header + Stack of Assistant Split / Repair View)
        main_col = QVBoxLayout()
        main_col.setContentsMargins(0, 0, 0, 0)
        main_col.setSpacing(0)

        self.header = HeaderBar(self)
        self.header.sidebar_toggle_requested.connect(self.toggle_sidebar)
        self.header.provider_changed.connect(self._on_provider_changed)
        self.header.model_changed.connect(self._on_model_changed)
        self.header.verify_auth_requested.connect(self.probe_active_provider)
        self.header.privacy_clicked.connect(lambda: self.open_settings(1))
        self.header.layout_mode_changed.connect(self.set_layout_mode)
        self.header.theme_toggle_requested.connect(self.toggle_theme)
        self.header.settings_requested.connect(lambda: self.open_settings(0))
        main_col.addWidget(self.header)

        self.workspace_stack = QStackedWidget()

        # Page 0: AI Assistant Split (ChatPanel | SpreadsheetPreviewPane)
        self.splitter = QSplitter(Qt.Orientation.Horizontal)
        self.splitter.setChildrenCollapsible(False)

        self.chat_panel = ChatPanel(self)
        self.chat_panel.composer.submit_requested.connect(self._on_composer_submit)
        self.chat_panel.composer.cancel_requested.connect(self.cancel_run)
        self.chat_panel.composer.add_excel_requested.connect(self._choose_workbooks)
        self.chat_panel.composer.attach_doc_requested.connect(self._choose_document)
        self.chat_panel.composer.remove_workbook_requested.connect(self.remove_workbook)
        self.chat_panel.composer.clear_doc_requested.connect(self.clear_attached_document)
        self.chat_panel.composer.clear_workflow_requested.connect(self._clear_active_workflow)
        self.chat_panel.composer.mode_changed.connect(self._on_output_mode_changed)
        self.chat_panel.composer.workbook_chip_clicked.connect(self._preview_workbook_path)
        self.chat_panel.preview_requested.connect(self._preview_workbook_sheet)
        self.chat_panel.open_folder_requested.connect(self._open_folder)
        self.chat_panel.use_as_input_requested.connect(self.use_output_as_input)
        self.chat_panel.save_workflow_requested.connect(self._save_workflow_from_snapshot)
        self.chat_panel.status_notice.connect(self.show_status_notice)

        self.preview = SpreadsheetPreviewPane(self)
        self.preview.open_workbook_requested.connect(self._choose_workbooks)
        # Re-bind sidebar workbook_selected now that preview exists
        self.sidebar.workbook_selected.connect(self._preview_workbook_path)

        self.splitter.addWidget(self.chat_panel)
        self.splitter.addWidget(self.preview)
        self.splitter.setStretchFactor(0, 11)
        self.splitter.setStretchFactor(1, 13)
        self.splitter.setSizes([610, 710])
        self.workspace_stack.addWidget(self.splitter)

        # Page 1: Deterministic Repair & Audit View
        self.repair_view = RepairAuditView(self.output_dir.parent / "ExcelGuard_Output", self)
        self.workspace_stack.addWidget(self.repair_view)

        main_col.addWidget(self.workspace_stack, 1)
        root_h.addLayout(main_col, 1)

        # Drag & Drop translucent overlay
        self.drop_overlay = QFrame(central)
        self.drop_overlay.setObjectName("DropOverlay")
        self.drop_overlay.setVisible(False)
        ov_lay = QVBoxLayout(self.drop_overlay)
        ov_lay.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lbl_ov = QLabel("Rilascia qui file Excel (.xlsx/.xlsm) o documenti (.pdf/.docx/.txt/.md)")
        lbl_ov.setObjectName("TitleLabel")
        lbl_ov.setAlignment(Qt.AlignmentFlag.AlignCenter)
        ov_lay.addWidget(lbl_ov)

    def _bind_shortcuts(self) -> None:
        QShortcut(QKeySequence("Ctrl+N"), self).activated.connect(self.new_conversation)
        QShortcut(QKeySequence("Ctrl+B"), self).activated.connect(self.toggle_sidebar)
        QShortcut(QKeySequence("Ctrl+,"), self).activated.connect(lambda: self.open_settings(0))
        QShortcut(QKeySequence("Ctrl+Shift+T"), self).activated.connect(self.toggle_theme)

    # ---------- Theme & Responsive Layout ----------

    def apply_theme(self, mode: ThemeMode | str) -> None:
        self._palette = get_palette(mode)
        self.prefs.theme = self._palette.mode.value
        self._store.save_preferences(self.prefs)
        self.setStyleSheet(build_stylesheet(self._palette))
        apply_windows_titlebar_theme(self, self._palette.mode == ThemeMode.DARK)

        self.sidebar.apply_theme(self._palette)
        self.header.apply_theme(self._palette)
        self.chat_panel.apply_theme(self._palette)
        self.preview.apply_theme(self._palette)
        self.repair_view.apply_theme(self._palette)
        self._refresh_sidebar()
        self._update_auth_badge_offline()

    def toggle_theme(self) -> None:
        next_mode = (
            ThemeMode.LIGHT if self._palette.mode == ThemeMode.DARK else ThemeMode.DARK
        )
        self.apply_theme(next_mode)

    def toggle_sidebar(self) -> None:
        collapsed = not self.sidebar.isVisible()
        self.sidebar.setVisible(not collapsed)
        self._sidebar_user_override = collapsed
        self.prefs.sidebar_collapsed = collapsed
        self._store.save_preferences(self.prefs)

    def set_layout_mode(self, mode: str) -> None:
        self.header.set_layout_mode(mode)
        if mode == "chat":
            self.chat_panel.setVisible(True)
            self.preview.setVisible(False)
        elif mode == "preview":
            self.chat_panel.setVisible(False)
            self.preview.setVisible(True)
        else:
            self.chat_panel.setVisible(True)
            self.preview.setVisible(True)

    def resizeEvent(self, event: Any) -> None:
        super().resizeEvent(event)
        self.drop_overlay.setGeometry(self.centralWidget().rect().adjusted(14, 14, -14, -14))
        if self._sidebar_user_override is None:
            self.sidebar.setVisible(self.width() >= 1060)

    # ---------- Drag & Drop ----------

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            paths = [Path(u.toLocalFile()) for u in event.mimeData().urls() if u.isLocalFile()]
            if any(
                p.suffix.lower() in (_EXCEL_EXTS | SUPPORTED_INSTRUCTION_EXTENSIONS)
                for p in paths
            ):
                event.acceptProposedAction()
                self.drop_overlay.setGeometry(
                    self.centralWidget().rect().adjusted(14, 14, -14, -14)
                )
                self.drop_overlay.setVisible(True)
                self.drop_overlay.raise_()
                return
        event.ignore()

    def dragLeaveEvent(self, _event: QDragLeaveEvent) -> None:
        self.drop_overlay.setVisible(False)

    def dropEvent(self, event: QDropEvent) -> None:
        self.drop_overlay.setVisible(False)
        if not event.mimeData().hasUrls():
            return
        paths = [Path(u.toLocalFile()) for u in event.mimeData().urls() if u.isLocalFile()]
        self.handle_dropped_files(paths)
        event.acceptProposedAction()

    def handle_dropped_files(self, paths: list[Path]) -> None:
        excel_files = [p for p in paths if p.suffix.lower() in _EXCEL_EXTS and p.is_file()]
        doc_files = [
            p
            for p in paths
            if p.suffix.lower() in SUPPORTED_INSTRUCTION_EXTENSIONS and p.is_file()
        ]
        if excel_files:
            merged = [*self.workbooks, *(p for p in excel_files if p not in self.workbooks)]
            self.set_workbooks(merged)
        if doc_files:
            self.attach_instruction_document(doc_files[0])

    # ---------- Provider, Auth & Settings ----------

    def _sync_header_provider(self) -> None:
        self.header.set_provider_and_model(self.prefs.provider, self.prefs.model)
        self.header.set_privacy_status(
            self.prefs.provider, self.prefs.compat_url, self.prefs.disclosure
        )
        self._update_auth_badge_offline()

    def _update_auth_badge_offline(self) -> None:
        choice = get_provider_choice(self.prefs.provider)
        if choice.kind == ProviderKind.CODEX:
            exe = find_codex_executable()
            if exe is not None:
                self.header.set_auth_status(
                    True,
                    "Codex pronto",
                    "Codex CLI rilevata (ChatGPT locale). Clicca per verificare quota.",
                )
            else:
                self.header.set_auth_status(
                    False,
                    "Codex non trovato",
                    "Installa @openai/codex e accedi con ChatGPT.",
                )
        elif choice.kind == ProviderKind.OLLAMA:
            self.header.set_auth_status(
                None, "Ollama · Verifica", "Clicca per verificare modelli locali su 127.0.0.1"
            )
        else:
            cfg = build_llm_config(choice.kind, self.prefs.model, self.prefs.compat_url)
            ok = bool(resolve_api_key(cfg))
            self.header.set_auth_status(
                ok,
                "API configurata" if ok else "Configura chiave",
                "Gestione credenziali di Windows",
            )

    def set_provider(self, provider: ProviderKind | str, model: str | None = None) -> None:
        choice = get_provider_choice(provider)
        self.prefs.provider = choice.kind.value
        self.prefs.model = model or choice.default_model
        self._store.save_preferences(self.prefs)
        self._sync_header_provider()

    def _on_provider_changed(self, provider_val: str) -> None:
        self.set_provider(provider_val)

    def _on_model_changed(self, model_text: str) -> None:
        if model_text:
            self.prefs.model = model_text
            self._store.save_preferences(self.prefs)

    def probe_active_provider(
        self,
        provider_override: str | None = None,
        url_override: str | None = None,
    ) -> None:
        kind = get_provider_choice(provider_override or self.prefs.provider).kind
        base_url = url_override if url_override is not None else self.prefs.compat_url
        self.header.set_auth_status(None, "Verifica…", "Controllo runtime in corso…")
        self._probe_worker.probe(kind, base_url)

    def _on_provider_probed(
        self,
        provider_val: str,
        ready: bool,
        detail: str,
        models: tuple[str, ...],
        quota_or_plan: str,
    ) -> None:
        if self._active_settings_dlg is not None:
            self._active_settings_dlg.set_probe_result(detail, models)
        if provider_val != self.prefs.provider:
            return
        if models:
            cur = self.prefs.model if self.prefs.model in models else models[0]
            self.prefs.model = cur
            self._store.save_preferences(self.prefs)
            self.header.set_provider_and_model(provider_val, cur, models)
        short = (
            f"Codex · {quota_or_plan}"
            if provider_val == ProviderKind.CODEX.value and ready and quota_or_plan
            else ("Connesso" if ready else "Non pronto")
        )
        self.header.set_auth_status(ready, short[:28], detail)
        self.show_status_notice(detail)

    def open_settings(self, initial_tab: int = 0) -> None:
        dlg = AdvancedSettingsDialog(
            self.prefs,
            workflows_dir=self.workflows_dir,
            palette=self._palette,
            initial_tab=initial_tab,
            parent=self,
        )
        self._active_settings_dlg = dlg
        dlg.probe_requested.connect(
            lambda p, u: self.probe_active_provider(provider_override=p, url_override=u)
        )
        try:
            if dlg.exec() == AdvancedSettingsDialog.DialogCode.Accepted:
                updated = dlg.updated_preferences()
                theme_changed = updated.theme != self.prefs.theme
                self.prefs = updated
                if self.prefs.output_dir:
                    self.output_dir = Path(self.prefs.output_dir)
                self._store.save_preferences(self.prefs)
                if theme_changed:
                    self.apply_theme(self.prefs.theme)
                self._sync_header_provider()
        finally:
            self._active_settings_dlg = None

    # ---------- Workbooks, Documents & Workflows ----------

    def set_workbooks(self, paths: list[Path]) -> None:
        loaded: list[WorkbookProfile] = []
        for p in paths:
            try:
                loaded.append(profile_workbook(Path(p)))
            except (
                OSError,
                ValueError,
                openpyxl.utils.exceptions.InvalidFileException,
                BadZipFile,
            ) as exc:
                QMessageBox.warning(self, "File Excel non valido", f"{Path(p).name}: {exc}")
        self.profiles = loaded
        self.workbooks = [p.path for p in loaded]
        self.active_conversation.workbooks = [str(p) for p in self.workbooks]
        self._store.save_conversations(self.conversations)
        self._sync_attachments_ui()
        self.preview.set_sources(self.workbooks)

    def remove_workbook(self, path: Path) -> None:
        target = Path(path)
        remaining = [p for p in self.workbooks if p != target]
        self.set_workbooks(remaining)

    def attach_instruction_document(self, path: Path) -> bool:
        try:
            loaded = load_instruction_document(Path(path))
        except DocumentLoadError as exc:
            QMessageBox.critical(self, "Errore Documento", str(exc))
            return False
        self._active_workflow = None
        self.attached_doc_path = loaded.path
        self.attached_doc_text = loaded.text
        self.active_conversation.attached_doc = str(loaded.path)
        self._store.save_conversations(self.conversations)
        self._sync_attachments_ui()
        self.show_status_notice(f"Allegato {loaded.path.name} ({loaded.char_count} caratteri)")
        return True

    def clear_attached_document(self) -> None:
        self._active_workflow = None
        self.attached_doc_path = None
        self.attached_doc_text = ""
        self.active_conversation.attached_doc = None
        self._store.save_conversations(self.conversations)
        self._sync_attachments_ui()

    def _clear_active_workflow(self) -> None:
        self._active_workflow = None
        self._sync_attachments_ui()

    def _sync_attachments_ui(self) -> None:
        doc_lbl = (
            f"{self.attached_doc_path.name}" if self.attached_doc_path else ""
        )
        wf_lbl = self._active_workflow.name if self._active_workflow else ""
        self.chat_panel.composer.set_attachments(self.profiles, doc_lbl, wf_lbl)
        self.sidebar.set_documents(self.profiles, self.attached_doc_path)
        sig = compute_schema_signature(self.profiles) if self.profiles else ""
        self.sidebar.set_workflows(list_assistant_workflows(self.workflows_dir), sig)

    def load_workflow_by_path(self, path: Path) -> AssistantWorkflow:
        wf = load_assistant_workflow(path)
        self._active_workflow = wf
        self.clear_attached_document()
        self.chat_panel.composer.set_mode(wf.mode)
        self.chat_panel.composer.set_text(wf.instruction)
        self._active_workflow = wf
        self._sync_attachments_ui()
        self.show_status_notice(f"Workflow '{wf.name}' caricato. Premi 'Elabora con AI'.")
        return wf

    def save_current_workflow(self, name: str, description: str = "") -> Path | None:
        snap = self._last_snapshot
        if not snap or snap.get("status") != WorkbookStatus.VALIDATO.value or not snap.get("code"):
            return None
        instruction = self._last_user_instruction() or self.chat_panel.composer.text()
        saved = save_assistant_workflow(
            name=name,
            description=description,
            instruction=instruction,
            mode=self.chat_panel.composer.mode(),
            provider=str(snap.get("provider") or ""),
            model=str(snap.get("model") or ""),
            code=str(snap.get("code") or ""),
            profiles=self.profiles,
            workflows_dir=self.workflows_dir,
        )
        self._sync_attachments_ui()
        self.show_status_notice(f"Workflow salvato: {saved.name}")
        return saved

    def _save_workflow_from_snapshot(self, snapshot: dict[str, Any]) -> None:
        self._last_snapshot = snapshot
        name, ok = QInputDialog.getText(
            self, "Salva Workflow AI", "Nome del workflow riutilizzabile:"
        )
        if ok and name.strip():
            self.save_current_workflow(name.strip())

    # ---------- Conversations & Follow-up Execution ----------

    def new_conversation(self) -> None:
        if self.is_busy:
            return
        conv = Conversation(mode=self.prefs.mode)
        self.conversations.insert(0, conv)
        self.active_conversation = conv
        self._active_workflow = None
        self.last_result = None
        self._last_snapshot = None
        self._store.save_conversations(self.conversations)
        self._load_conversation_into_ui(conv)
        self._refresh_sidebar()

    def select_conversation(self, conv_id: str) -> None:
        if self.is_busy:
            return
        conv = next((c for c in self.conversations if c.id == conv_id), None)
        if conv is None:
            return
        self.active_conversation = conv
        self._load_conversation_into_ui(conv)
        self._refresh_sidebar()

    def delete_conversation(self, conv_id: str) -> None:
        if self.is_busy or len(self.conversations) <= 1:
            return
        self.conversations = [c for c in self.conversations if c.id != conv_id]
        if self.active_conversation.id == conv_id:
            self.active_conversation = self.conversations[0]
            self._load_conversation_into_ui(self.active_conversation)
        self._store.save_conversations(self.conversations)
        self._refresh_sidebar()

    def _load_conversation_into_ui(self, conv: Conversation) -> None:
        self.header.set_conversation_title(conv.title)
        self.chat_panel.composer.set_mode(conv.mode)
        valid_wbs = [Path(p) for p in conv.workbooks if Path(p).is_file()]
        self.set_workbooks(valid_wbs)
        if conv.attached_doc and Path(conv.attached_doc).is_file():
            self.attach_instruction_document(Path(conv.attached_doc))
        else:
            self.attached_doc_path = None
            self.attached_doc_text = ""
        self.chat_panel.load_conversation(conv)
        if conv.last_output_path and Path(conv.last_output_path).is_file():
            self.preview.set_output_workbook(Path(conv.last_output_path), select=True)
        else:
            self.preview.set_output_workbook(None, select=False)
        self._sync_attachments_ui()

    def _refresh_sidebar(self) -> None:
        self.sidebar.set_conversations(self.conversations, self.active_conversation.id)
        self.sidebar.set_history(self.history)
        self._sync_attachments_ui()

    def _on_composer_submit(self, text: str) -> None:
        self.start_run(instruction_override=text)

    def _last_user_instruction(self) -> str:
        for msg in reversed(self.active_conversation.messages):
            if msg.role == "user" and msg.text.strip():
                return msg.text.strip()
        return ""

    def _build_combined_instruction(self, user_text: str) -> str | None:
        if not self.profiles:
            QMessageBox.warning(
                self, "Nessun file Excel", "Carica prima almeno un file Excel."
            )
            return None

        doc_text = ""
        if self.attached_doc_path:
            try:
                doc_text = load_instruction_document(self.attached_doc_path).text
                self.attached_doc_text = doc_text
            except DocumentLoadError as exc:
                QMessageBox.critical(self, "Documento non disponibile", str(exc))
                return None

        clean_user = user_text.strip()
        if not clean_user and not doc_text.strip():
            QMessageBox.warning(
                self,
                "Istruzioni mancanti",
                "Scrivi cosa vuoi ottenere o allega un documento di istruzioni.",
            )
            return None

        prior_user_msgs = [
            m.text.strip()
            for m in self.active_conversation.messages
            if m.role == "user" and m.text.strip()
        ]
        is_saved_wf_run = (
            self._active_workflow is not None
            and clean_user == self._active_workflow.instruction.strip()
        )
        is_exact_repeat = bool(prior_user_msgs) and clean_user == prior_user_msgs[-1]
        parts: list[str] = []
        if doc_text.strip():
            parts.append(doc_text.strip())
        if prior_user_msgs and clean_user and not is_saved_wf_run and not is_exact_repeat:
            # Keep follow-up context self-contained without exposing local file paths.
            context_tail = "\n".join(f"- {p}" for p in prior_user_msgs[-2:])
            parts.append(
                f"Contesto richieste precedenti:\n{context_tail}\n\n"
                f"Nuova istruzione da applicare:\n{clean_user}"
            )
        elif clean_user:
            parts.append(clean_user)
        return "\n\n".join(parts).strip()

    def start_run(
        self,
        *,
        instruction_override: str | None = None,
        use_com: bool | None = None,
        overwrite: bool | None = None,
    ) -> bool:
        if self.is_busy:
            return False

        raw_input = (
            instruction_override
            if instruction_override is not None
            else self.chat_panel.composer.text()
        )
        combined = self._build_combined_instruction(raw_input)
        if combined is None:
            return False

        cfg = build_llm_config(self.prefs.provider, self.prefs.model, self.prefs.compat_url)
        external = is_external_provider(cfg.provider, cfg.base_url)
        disclosure = (
            Disclosure(self.prefs.disclosure) if external else Disclosure.SCHEMA
        )

        # Record user turn
        display_text = raw_input.strip() or (
            f"[Istruzioni da {self.attached_doc_path.name}]"
            if self.attached_doc_path
            else combined
        )
        att_names = [p.name for p in self.workbooks]
        if self.attached_doc_path:
            att_names.append(self.attached_doc_path.name)
        user_msg = ChatMessage(
            id=uuid.uuid4().hex[:10],
            role="user",
            text=display_text,
            attachments=att_names,
        )
        if len(self.active_conversation.messages) == 0:
            self.active_conversation.title = display_text[:42]
            self.header.set_conversation_title(self.active_conversation.title)
        self.active_conversation.messages.append(user_msg)
        self.chat_panel.append_user_message(user_msg)
        if instruction_override is None or instruction_override == self.chat_panel.composer.text():
            self.chat_panel.composer.clear_text()

        mode = self.chat_panel.composer.mode()
        self.active_conversation.mode = mode
        self._store.save_conversations(self.conversations)

        if (
            self._active_workflow is not None
            and raw_input.strip() != self._active_workflow.instruction.strip()
        ):
            self._active_workflow = None

        reusable = (
            self._active_workflow
            if (
                self._active_workflow
                and self._active_workflow.matches_schema(self.profiles)
                and raw_input.strip() == self._active_workflow.instruction.strip()
            )
            else None
        )

        self._run_id += 1
        self._cancel_event.clear()
        self.is_busy = True
        self.chat_panel.composer.set_busy(True)
        choice = get_provider_choice(cfg.provider)
        self.chat_panel.start_progress(choice.label, cfg.model)

        self._assistant_worker.start(
            run_id=self._run_id,
            instruction=combined,
            sources=list(self.workbooks),
            config=cfg,
            output_dir=self.output_dir,
            mode=mode,
            disclosure=disclosure,
            authorize_sample=self.prefs.authorize_sample,
            use_com=self.prefs.use_com if use_com is None else use_com,
            overwrite=self.prefs.overwrite if overwrite is None else overwrite,
            workflows_dir=self.workflows_dir,
            cached_workflow=reusable,
            profiles=list(self.profiles),
            cancel_event=self._cancel_event,
        )
        return True

    def cancel_run(self) -> None:
        if self.is_busy:
            self._cancel_event.set()
            self.chat_panel.update_progress("Annullamento richiesto…")

    def _on_worker_progress(self, run_id: int, msg: str) -> None:
        if run_id == self._run_id:
            self.chat_panel.update_progress(msg)

    def _on_consent_requested(
        self,
        run_id: int,
        summary: str,
        payload: str,
        decision_event: threading.Event,
        approved_box: list[bool],
    ) -> None:
        try:
            if run_id != self._run_id:
                approved_box.append(False)
                return
            if callable(self._consent_hook):
                approved_box.append(bool(self._consent_hook(summary, payload)))
                return
            dlg = OnlineConsentDialog(summary, payload, palette=self._palette, parent=self)
            res = dlg.exec() == OnlineConsentDialog.DialogCode.Accepted
            approved_box.append(res)
        finally:
            decision_event.set()

    def _on_worker_finished(self, run_id: int, res: AssistantRunResult) -> None:
        if run_id != self._run_id:
            return
        self.is_busy = False
        self.chat_panel.composer.set_busy(False)
        self.last_result = res
        snap = result_to_snapshot(res)
        self._last_snapshot = snap

        eff_status = compute_effective_status(res)
        asst_msg = ChatMessage(
            id=uuid.uuid4().hex[:10],
            role="assistant",
            text=str(snap["explanation"]),
            status=eff_status.value,
            output_path=snap.get("output_path"),
            result_snapshot=snap,
        )
        self.active_conversation.messages.append(asst_msg)
        self.active_conversation.last_status = eff_status.value
        if res.output_path and res.output_path.exists():
            self.active_conversation.last_output_path = str(res.output_path)
            self.preview.set_output_workbook(res.output_path, select=True)

        self.chat_panel.append_result_snapshot(snap)
        self._store.save_conversations(self.conversations)

        # Record in run history
        last_u = self._last_user_instruction()
        self.history.insert(
            0,
            HistoryEntry(
                run_id=res.run_id,
                timestamp=asst_msg.timestamp,
                conversation_id=self.active_conversation.id,
                instruction_preview=last_u[:70],
                provider=res.provider,
                model=res.model,
                status=eff_status.value,
                output_path=str(res.output_path) if res.output_path else None,
                elapsed_seconds=res.elapsed_seconds,
                from_cache=res.from_cache,
                attempts_count=len(res.attempts),
            ),
        )
        self._store.save_history(self.history)
        self._refresh_sidebar()

    def _on_worker_failed(self, run_id: int, error_msg: str) -> None:
        if run_id != self._run_id:
            return
        self.is_busy = False
        self.chat_panel.composer.set_busy(False)
        self.chat_panel.stop_progress()
        snap = {
            "run_id": f"err-{run_id}",
            "status": WorkbookStatus.ERRORE.value,
            "output_path": None,
            "sheets_created": [],
            "explanation": error_msg,
            "code": "",
            "from_cache": False,
            "used_com": False,
            "provider": self.prefs.provider,
            "model": self.prefs.model,
            "elapsed_seconds": 0.0,
            "checks": [],
            "attempts": [],
            "error_detail": error_msg,
        }
        self._last_snapshot = snap
        self.chat_panel.append_result_snapshot(snap)

    def use_output_as_input(self, path: Path) -> None:
        target = Path(path)
        if target.is_file():
            self.set_workbooks([target])
            self.show_status_notice(
                f"{target.name} impostato come input per la prossima istruzione."
            )

    def _on_output_mode_changed(self, mode: str) -> None:
        self.prefs.mode = mode
        self.active_conversation.mode = mode
        self._store.save_preferences(self.prefs)
        self._store.save_conversations(self.conversations)

    def _on_history_selected(self, conv_id: str, output_path: str) -> None:
        if conv_id:
            self.select_conversation(conv_id)
        if output_path and Path(output_path).is_file():
            self.preview.show_workbook(Path(output_path))

    def _on_workspace_mode_changed(self, mode: str) -> None:
        self.workspace_stack.setCurrentIndex(0 if mode == "assistant" else 1)

    def _preview_workbook_path(self, path: Path) -> None:
        self.preview.show_workbook(path)

    def _preview_workbook_sheet(self, path: Path, sheet: str) -> None:
        self.preview.show_workbook(path, sheet or None)

    def _open_folder(self, folder: Path) -> None:
        folder.mkdir(parents=True, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(str(folder))  # noqa: S606

    def _choose_workbooks(self) -> None:
        chosen, _ = QFileDialog.getOpenFileNames(
            self,
            "Seleziona uno o più file Excel",
            "",
            "Workbook Excel (*.xlsx *.xlsm);;Tutti i file (*.*)",
        )
        if chosen:
            merged = [
                *self.workbooks,
                *(Path(p) for p in chosen if Path(p) not in self.workbooks),
            ]
            self.set_workbooks(merged)

    def _choose_document(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            "Allega documento di istruzioni",
            "",
            "Documenti Istruzioni (*.pdf *.docx *.txt *.md *.markdown);;Tutti i file (*.*)",
        )
        if chosen:
            self.attach_instruction_document(Path(chosen))

    def show_status_notice(self, message: str) -> None:
        self.statusBar().showMessage(message, 5000)
