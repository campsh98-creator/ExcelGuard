"""Collapsible left sidebar for conversations, documents, workflows, and history."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QButtonGroup,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QScrollArea,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from excelguard import __version__
from excelguard.copilot.assistant_workflows import AssistantWorkflowMeta
from excelguard.copilot.models import WorkbookProfile
from excelguard.models import WorkbookStatus
from excelguard.ui.icons import render_icon, render_pixmap
from excelguard.ui.state import Conversation, HistoryEntry
from excelguard.ui.theme import DARK_PALETTE, ThemePalette


class SidebarWidget(QWidget):
    """Linear-inspired left navigation rail with 4 focused workspace sections."""

    new_conversation_requested = Signal()
    conversation_selected = Signal(str)
    conversation_deleted = Signal(str)
    add_workbook_requested = Signal()
    attach_doc_requested = Signal()
    workbook_selected = Signal(Path)
    workbook_removed = Signal(Path)
    doc_cleared = Signal()
    workflow_load_requested = Signal(Path)
    history_selected = Signal(str, str)  # conversation_id, output_path
    workspace_mode_changed = Signal(str)  # "assistant" | "repair"
    settings_requested = Signal()
    theme_toggle_requested = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("SidebarPanel")
        self.setFixedWidth(278)
        self._palette = DARK_PALETTE
        self._workspace_mode = "assistant"
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(10, 12, 10, 10)
        root.setSpacing(10)

        # Brand Header + New Chat
        brand_row = QHBoxLayout()
        brand_row.setSpacing(8)
        self.brand_icon = QLabel()
        brand_row.addWidget(self.brand_icon)

        brand_title = QLabel("ExcelGuard")
        brand_title.setObjectName("TitleLabel")
        brand_row.addWidget(brand_title)

        ver = QLabel(f"v{__version__[:3]}")
        ver.setObjectName("BadgeAccent")
        brand_row.addWidget(ver)
        brand_row.addStretch(1)
        root.addLayout(brand_row)

        self.btn_new_chat = QPushButton("Nuova conversazione")
        self.btn_new_chat.setObjectName("PrimaryBtn")
        self.btn_new_chat.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_new_chat.clicked.connect(self.new_conversation_requested.emit)
        root.addWidget(self.btn_new_chat)

        # Section switcher pills
        nav_row = QHBoxLayout()
        nav_row.setSpacing(3)
        self._nav_grp = QButtonGroup(self)
        self._nav_grp.setExclusive(True)
        self._nav_buttons: dict[int, QPushButton] = {}
        for idx, (label, icon) in enumerate(
            [
                ("Chat", "chat"),
                ("File", "file_excel"),
                ("Workflow", "workflow"),
                ("Storico", "history"),
            ]
        ):
            btn = QPushButton(label)
            btn.setObjectName("SidebarNavBtn")
            btn.setCheckable(True)
            btn.setChecked(idx == 0)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setProperty("icon_name", icon)
            btn.setIconSize(btn.iconSize() * 0.78)
            self._nav_grp.addButton(btn, idx)
            self._nav_buttons[idx] = btn
            nav_row.addWidget(btn)
        self._nav_grp.idClicked.connect(self._on_nav_clicked)
        root.addLayout(nav_row)

        # Stacked scrollable pages
        self.stack = QStackedWidget()
        self._page_layouts: list[QVBoxLayout] = []
        for _ in range(4):
            scroll = QScrollArea()
            scroll.setWidgetResizable(True)
            scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
            host = QWidget()
            lay = QVBoxLayout(host)
            lay.setContentsMargins(0, 2, 2, 4)
            lay.setSpacing(5)
            lay.addStretch(1)
            scroll.setWidget(host)
            self.stack.addWidget(scroll)
            self._page_layouts.append(lay)
        root.addWidget(self.stack, 1)

        # Footer: Assistant vs Repair switcher + Theme + Settings
        sep = QFrame()
        sep.setFrameShape(QFrame.Shape.HLine)
        root.addWidget(sep)

        mode_row = QHBoxLayout()
        mode_row.setSpacing(4)
        self.btn_ws_ai = QPushButton("Assistente AI")
        self.btn_ws_ai.setObjectName("PillBtn")
        self.btn_ws_ai.setCheckable(True)
        self.btn_ws_ai.setChecked(True)
        self.btn_ws_repair = QPushButton("Riparazione")
        self.btn_ws_repair.setObjectName("PillBtn")
        self.btn_ws_repair.setCheckable(True)
        ws_grp = QButtonGroup(self)
        ws_grp.setExclusive(True)
        ws_grp.addButton(self.btn_ws_ai)
        ws_grp.addButton(self.btn_ws_repair)
        self.btn_ws_ai.clicked.connect(lambda: self._switch_ws("assistant"))
        self.btn_ws_repair.clicked.connect(lambda: self._switch_ws("repair"))
        mode_row.addWidget(self.btn_ws_ai, 1)
        mode_row.addWidget(self.btn_ws_repair, 1)
        root.addLayout(mode_row)

        foot = QHBoxLayout()
        foot.setSpacing(6)
        self.btn_theme = QPushButton("Tema")
        self.btn_theme.setObjectName("GhostBtn")
        self.btn_theme.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_theme.clicked.connect(self.theme_toggle_requested.emit)
        foot.addWidget(self.btn_theme, 1)

        self.btn_settings = QPushButton("Impostazioni")
        self.btn_settings.setObjectName("GhostBtn")
        self.btn_settings.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_settings.clicked.connect(self.settings_requested.emit)
        foot.addWidget(self.btn_settings, 1)
        root.addLayout(foot)

    def _on_nav_clicked(self, idx: int) -> None:
        self.stack.setCurrentIndex(idx)

    def select_tab(self, idx: int) -> None:
        if idx in self._nav_buttons:
            self._nav_buttons[idx].setChecked(True)
            self.stack.setCurrentIndex(idx)

    def _switch_ws(self, mode: str) -> None:
        self._workspace_mode = mode
        self.btn_ws_ai.setChecked(mode == "assistant")
        self.btn_ws_repair.setChecked(mode == "repair")
        self.workspace_mode_changed.emit(mode)

    def _clear_page(self, page_idx: int) -> QVBoxLayout:
        lay = self._page_layouts[page_idx]
        while lay.count() > 1:
            item = lay.takeAt(0)
            w = item.widget()
            if w is not None:
                w.hide()
                w.setParent(None)
                w.deleteLater()
        return lay

    def _append_to_page(self, page_idx: int, widget: QWidget) -> None:
        lay = self._page_layouts[page_idx]
        lay.insertWidget(max(0, lay.count() - 1), widget)

    def set_conversations(self, conversations: list[Conversation], active_id: str) -> None:
        self._clear_page(0)
        if not conversations:
            lbl = QLabel("Nessuna conversazione salvata.")
            lbl.setObjectName("MutedLabel")
            self._append_to_page(0, lbl)
            return

        for conv in conversations:
            card = QFrame()
            card.setObjectName("SidebarItemCard")
            card.setProperty("active", conv.id == active_id)
            row = QHBoxLayout(card)
            row.setContentsMargins(8, 6, 6, 6)
            row.setSpacing(6)

            dot_color = self._palette.text_muted
            if conv.last_status == WorkbookStatus.VALIDATO.value:
                dot_color = self._palette.success
            elif conv.last_status in (
                WorkbookStatus.ERRORE.value,
                WorkbookStatus.DA_VERIFICARE.value,
            ):
                dot_color = self._palette.warning

            safe_title = (conv.title[:28] + ("…" if len(conv.title) > 28 else "")).replace(
                "&", "&&"
            )
            btn = QPushButton(safe_title)
            btn.setObjectName("GhostBtn")
            btn.setStyleSheet("text-align: left; padding: 2px 4px;")
            btn.setIcon(render_icon("chat", dot_color, 13))
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.clicked.connect(lambda _c=False, cid=conv.id: self.conversation_selected.emit(cid))
            row.addWidget(btn, 1)

            if len(conversations) > 1:
                del_btn = QPushButton()
                del_btn.setObjectName("IconBtn")
                del_btn.setFixedSize(22, 22)
                del_btn.setIcon(render_icon("trash", self._palette.text_muted, 12))
                del_btn.setCursor(Qt.CursorShape.PointingHandCursor)
                del_btn.setToolTip("Elimina conversazione")
                del_btn.clicked.connect(
                    lambda _c=False, cid=conv.id: self.conversation_deleted.emit(cid)
                )
                row.addWidget(del_btn)
            self._append_to_page(0, card)

    def set_documents(
        self, profiles: list[WorkbookProfile], attached_doc: Path | None
    ) -> None:
        self._clear_page(1)

        actions = QWidget()
        act_lay = QHBoxLayout(actions)
        act_lay.setContentsMargins(0, 0, 0, 4)
        act_lay.setSpacing(6)
        b_xl = QPushButton("+ Excel")
        b_xl.setCursor(Qt.CursorShape.PointingHandCursor)
        b_xl.clicked.connect(self.add_workbook_requested.emit)
        b_doc = QPushButton("+ Doc")
        b_doc.setCursor(Qt.CursorShape.PointingHandCursor)
        b_doc.clicked.connect(self.attach_doc_requested.emit)
        act_lay.addWidget(b_xl, 1)
        act_lay.addWidget(b_doc, 1)
        self._append_to_page(1, actions)

        lbl_xl = QLabel("WORKBOOK ATTIVI")
        lbl_xl.setObjectName("SectionTitle")
        self._append_to_page(1, lbl_xl)

        if not profiles:
            empty = QLabel("Nessun file Excel caricato.")
            empty.setObjectName("MutedLabel")
            self._append_to_page(1, empty)
        else:
            for prof in profiles:
                card = QFrame()
                card.setObjectName("SidebarItemCard")
                lay = QVBoxLayout(card)
                lay.setContentsMargins(8, 6, 6, 6)
                lay.setSpacing(2)

                top = QHBoxLayout()
                btn = QPushButton(prof.path.name.replace("&", "&&"))
                btn.setObjectName("GhostBtn")
                btn.setStyleSheet("text-align: left; padding: 1px 2px; font-weight: 600;")
                btn.setIcon(render_icon("file_excel", self._palette.success, 13))
                btn.setCursor(Qt.CursorShape.PointingHandCursor)
                btn.clicked.connect(
                    lambda _c=False, p=prof.path: self.workbook_selected.emit(p)
                )
                top.addWidget(btn, 1)

                rm = QPushButton()
                rm.setObjectName("IconBtn")
                rm.setFixedSize(20, 20)
                rm.setIcon(render_icon("close", self._palette.text_muted, 11))
                rm.clicked.connect(lambda _c=False, p=prof.path: self.workbook_removed.emit(p))
                top.addWidget(rm)
                lay.addLayout(top)

                sheets_txt = ", ".join(
                    f"{s.name} ({s.row_count})" for s in prof.sheets[:3]
                )
                sub = QLabel(sheets_txt or "Workbook")
                sub.setObjectName("SubtleLabel")
                sub.setWordWrap(True)
                lay.addWidget(sub)
                self._append_to_page(1, card)

        lbl_doc = QLabel("DOCUMENTO ISTRUZIONI")
        lbl_doc.setObjectName("SectionTitle")
        self._append_to_page(1, lbl_doc)

        if attached_doc is None:
            empty_d = QLabel("Nessun documento allegato.")
            empty_d.setObjectName("MutedLabel")
            self._append_to_page(1, empty_d)
        else:
            card = QFrame()
            card.setObjectName("SidebarItemCard")
            row = QHBoxLayout(card)
            row.setContentsMargins(8, 6, 6, 6)
            lbl = QLabel(attached_doc.name)
            lbl.setWordWrap(True)
            row.addWidget(lbl, 1)
            rm = QPushButton()
            rm.setObjectName("IconBtn")
            rm.setFixedSize(20, 20)
            rm.setIcon(render_icon("close", self._palette.text_muted, 11))
            rm.clicked.connect(self.doc_cleared.emit)
            row.addWidget(rm)
            self._append_to_page(1, card)

    def set_workflows(
        self, items: list[AssistantWorkflowMeta], current_schema_sig: str = ""
    ) -> None:
        self._clear_page(2)
        if not items:
            empty = QLabel(
                "Nessun workflow salvato.\nGenera un risultato VALIDATO e clicca 'Salva workflow'."
            )
            empty.setObjectName("MutedLabel")
            empty.setWordWrap(True)
            self._append_to_page(2, empty)
            return

        for meta in items:
            card = QFrame()
            card.setObjectName("SidebarItemCard")
            lay = QVBoxLayout(card)
            lay.setContentsMargins(8, 6, 8, 6)
            lay.setSpacing(3)

            btn = QPushButton(meta.name.replace("&", "&&"))
            btn.setObjectName("GhostBtn")
            btn.setStyleSheet("text-align: left; padding: 1px 2px; font-weight: 600;")
            btn.setIcon(render_icon("workflow", self._palette.accent, 13))
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.clicked.connect(
                lambda _c=False, p=meta.path: self.workflow_load_requested.emit(p)
            )
            lay.addWidget(btn)

            if current_schema_sig and meta.schema_signature == current_schema_sig:
                match_lbl = QLabel("Schema compatibile · 0 token")
                match_lbl.setObjectName("BadgeSuccess")
                lay.addWidget(match_lbl, 0, Qt.AlignmentFlag.AlignLeft)
            else:
                sub = QLabel(f"{meta.provider} · {meta.model}".strip(" ·"))
                sub.setObjectName("SubtleLabel")
                lay.addWidget(sub)
            self._append_to_page(2, card)

    def set_history(self, entries: list[HistoryEntry]) -> None:
        self._clear_page(3)
        if not entries:
            empty = QLabel("Nessuna esecuzione registrata.")
            empty.setObjectName("MutedLabel")
            self._append_to_page(3, empty)
            return

        for entry in entries[:30]:
            card = QFrame()
            card.setObjectName("SidebarItemCard")
            lay = QVBoxLayout(card)
            lay.setContentsMargins(8, 6, 8, 6)
            lay.setSpacing(3)

            top = QHBoxLayout()
            badge = QLabel(entry.status)
            if entry.status == WorkbookStatus.VALIDATO.value:
                badge.setObjectName("BadgeSuccess")
            elif entry.status == WorkbookStatus.ERRORE.value:
                badge.setObjectName("BadgeError")
            else:
                badge.setObjectName("BadgeWarning")
            top.addWidget(badge)
            top.addStretch(1)
            t_lbl = QLabel(f"{entry.elapsed_seconds:.1f}s")
            t_lbl.setObjectName("SubtleLabel")
            top.addWidget(t_lbl)
            lay.addLayout(top)

            btn = QPushButton((entry.instruction_preview[:44] or entry.run_id).replace("&", "&&"))
            btn.setObjectName("GhostBtn")
            btn.setStyleSheet("text-align: left; padding: 1px 2px; font-size: 12px;")
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.clicked.connect(
                lambda _c=False, cid=entry.conversation_id, op=(
                    entry.output_path or ""
                ): self.history_selected.emit(cid, op)
            )
            lay.addWidget(btn)
            self._append_to_page(3, card)

    def apply_theme(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.brand_icon.setPixmap(render_pixmap("logo", palette.accent, 22))
        self.btn_new_chat.setIcon(render_icon("plus", "#FFFFFF", 14))
        for btn in self._nav_buttons.values():
            icon_name = str(btn.property("icon_name") or "chat")
            btn.setIcon(render_icon(icon_name, palette.text_secondary, 13))
        self.btn_ws_ai.setIcon(render_icon("sparkles", palette.accent, 13))
        self.btn_ws_repair.setIcon(render_icon("wrench", palette.text_secondary, 13))
        self.btn_theme.setIcon(
            render_icon(
                "sun" if palette.mode == "dark" else "moon",
                palette.text_secondary,
                14,
            )
        )
        self.btn_theme.setText("Chiaro" if palette.mode == "dark" else "Scuro")
        self.btn_settings.setIcon(render_icon("settings", palette.text_secondary, 14))
