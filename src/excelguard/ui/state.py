"""Local-only conversation, history, and UI preference persistence."""

from __future__ import annotations

import datetime as dt
import json
import uuid
from dataclasses import asdict, dataclass, field
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import Any

from excelguard.copilot.llm_providers import DEFAULT_CODEX_MODEL, ProviderKind
from excelguard.copilot.privacy import Disclosure


def _utc_now() -> str:
    return dt.datetime.now(dt.UTC).isoformat(timespec="seconds")


def _atomic_write_json(path: Path, payload: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(
        dir=path.parent, delete=False, mode="w", encoding="utf-8"
    ) as tmp:
        tmp_path = Path(tmp.name)
    try:
        tmp_path.write_text(
            json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8"
        )
        tmp_path.replace(path)
    finally:
        tmp_path.unlink(missing_ok=True)


@dataclass
class ChatMessage:
    id: str
    role: str  # "user" | "assistant"
    text: str
    timestamp: str = field(default_factory=_utc_now)
    attachments: list[str] = field(default_factory=list)
    status: str | None = None
    output_path: str | None = None
    result_snapshot: dict[str, Any] | None = None

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> ChatMessage:
        return cls(
            id=str(data.get("id") or uuid.uuid4().hex[:10]),
            role=str(data.get("role") or "user"),
            text=str(data.get("text") or ""),
            timestamp=str(data.get("timestamp") or _utc_now()),
            attachments=[str(x) for x in (data.get("attachments") or [])],
            status=data.get("status"),
            output_path=data.get("output_path"),
            result_snapshot=data.get("result_snapshot"),
        )


@dataclass
class Conversation:
    id: str = field(default_factory=lambda: uuid.uuid4().hex[:12])
    title: str = "Nuova conversazione"
    created_at: str = field(default_factory=_utc_now)
    updated_at: str = field(default_factory=_utc_now)
    workbooks: list[str] = field(default_factory=list)
    attached_doc: str | None = None
    mode: str = "new_workbook"
    messages: list[ChatMessage] = field(default_factory=list)
    last_output_path: str | None = None
    last_status: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "title": self.title,
            "created_at": self.created_at,
            "updated_at": self.updated_at,
            "workbooks": self.workbooks,
            "attached_doc": self.attached_doc,
            "mode": self.mode,
            "messages": [asdict(m) for m in self.messages],
            "last_output_path": self.last_output_path,
            "last_status": self.last_status,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> Conversation:
        return cls(
            id=str(data.get("id") or uuid.uuid4().hex[:12]),
            title=str(data.get("title") or "Nuova conversazione"),
            created_at=str(data.get("created_at") or _utc_now()),
            updated_at=str(data.get("updated_at") or _utc_now()),
            workbooks=[str(p) for p in (data.get("workbooks") or [])],
            attached_doc=data.get("attached_doc"),
            mode=str(data.get("mode") or "new_workbook"),
            messages=[ChatMessage.from_dict(m) for m in (data.get("messages") or [])],
            last_output_path=data.get("last_output_path"),
            last_status=data.get("last_status"),
        )


@dataclass
class HistoryEntry:
    run_id: str
    timestamp: str
    conversation_id: str
    instruction_preview: str
    provider: str
    model: str
    status: str
    output_path: str | None
    elapsed_seconds: float
    from_cache: bool = False
    attempts_count: int = 1

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> HistoryEntry:
        return cls(
            run_id=str(data.get("run_id") or ""),
            timestamp=str(data.get("timestamp") or _utc_now()),
            conversation_id=str(data.get("conversation_id") or ""),
            instruction_preview=str(data.get("instruction_preview") or ""),
            provider=str(data.get("provider") or ""),
            model=str(data.get("model") or ""),
            status=str(data.get("status") or ""),
            output_path=data.get("output_path"),
            elapsed_seconds=float(data.get("elapsed_seconds") or 0.0),
            from_cache=bool(data.get("from_cache", False)),
            attempts_count=int(data.get("attempts_count") or 1),
        )


@dataclass
class UIPreferences:
    theme: str = "dark"
    provider: str = ProviderKind.CODEX.value
    model: str = DEFAULT_CODEX_MODEL
    compat_url: str = "https://openrouter.ai/api/v1"
    disclosure: str = Disclosure.SCHEMA.value
    authorize_sample: bool = False
    output_dir: str = ""
    mode: str = "new_workbook"
    use_com: bool = True
    overwrite: bool = False
    sidebar_collapsed: bool = False

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> UIPreferences:
        defaults = cls()
        return cls(
            theme=str(data.get("theme") or defaults.theme),
            provider=str(data.get("provider") or defaults.provider),
            model=str(data.get("model") or defaults.model),
            compat_url=str(data.get("compat_url") or defaults.compat_url),
            disclosure=str(data.get("disclosure") or defaults.disclosure),
            authorize_sample=bool(data.get("authorize_sample", defaults.authorize_sample)),
            output_dir=str(data.get("output_dir") or defaults.output_dir),
            mode=str(data.get("mode") or defaults.mode),
            use_com=bool(data.get("use_com", defaults.use_com)),
            overwrite=bool(data.get("overwrite", defaults.overwrite)),
            sidebar_collapsed=bool(data.get("sidebar_collapsed", defaults.sidebar_collapsed)),
        )


class UIStateStore:
    """Persist conversations, run history, and preferences locally without secrets."""

    def __init__(self, state_dir: Path) -> None:
        self.state_dir = Path(state_dir)
        self.prefs_path = self.state_dir / "prefs.json"
        self.conversations_path = self.state_dir / "conversations.json"
        self.history_path = self.state_dir / "history.json"

    def load_preferences(self) -> UIPreferences:
        if not self.prefs_path.is_file():
            return UIPreferences()
        try:
            raw = json.loads(self.prefs_path.read_text(encoding="utf-8"))
            if isinstance(raw, dict):
                return UIPreferences.from_dict(raw)
        except (OSError, ValueError, TypeError):
            pass
        return UIPreferences()

    def save_preferences(self, prefs: UIPreferences) -> None:
        try:
            _atomic_write_json(self.prefs_path, asdict(prefs))
        except OSError:
            pass

    def load_conversations(self) -> list[Conversation]:
        if not self.conversations_path.is_file():
            return []
        try:
            raw = json.loads(self.conversations_path.read_text(encoding="utf-8"))
            if isinstance(raw, list):
                return [Conversation.from_dict(item) for item in raw if isinstance(item, dict)]
        except (OSError, ValueError, TypeError):
            pass
        return []

    def save_conversations(self, conversations: list[Conversation]) -> None:
        try:
            _atomic_write_json(
                self.conversations_path,
                [c.to_dict() for c in conversations[:40]],
            )
        except OSError:
            pass

    def load_history(self) -> list[HistoryEntry]:
        if not self.history_path.is_file():
            return []
        try:
            raw = json.loads(self.history_path.read_text(encoding="utf-8"))
            if isinstance(raw, list):
                return [HistoryEntry.from_dict(item) for item in raw if isinstance(item, dict)]
        except (OSError, ValueError, TypeError):
            pass
        return []

    def save_history(self, entries: list[HistoryEntry]) -> None:
        try:
            _atomic_write_json(
                self.history_path,
                [asdict(e) for e in entries[:80]],
            )
        except OSError:
            pass
