"""Verified Python script cache and reusable v0.6 Assistant workflows."""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import re
from dataclasses import dataclass
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import Any

from excelguard.copilot.models import WorkbookProfile

ASSISTANT_WORKFLOW_SCHEMA = "2.0"


def _slugify(name: str) -> str:
    slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", name.strip()).strip("_").lower()
    return slug or "assistant_workflow"


def compute_schema_signature(profiles: list[WorkbookProfile]) -> str:
    """Compute a structural signature over sheet names, header rows, and column types."""
    shape = [
        [
            [sheet.name, sheet.header_row, [[col.name, col.inferred_type] for col in sheet.columns]]
            for sheet in prof.sheets
        ]
        for prof in profiles
    ]
    raw = json.dumps(shape, ensure_ascii=False, separators=(",", ":"))
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def compute_exact_cache_key(
    instruction: str,
    profiles: list[WorkbookProfile],
    mode: str,
) -> str:
    """Compute SHA-256 key binding exact instruction, source SHA-256s, selected sheets, and mode."""
    bindings = [
        [prof.path.name, prof.sha256, prof.selected_sheet]
        for prof in profiles
    ]
    # Older approvals used weaker formula and reviewer verdict checks.
    payload = json.dumps(["v06.1", instruction.strip(), bindings, mode], ensure_ascii=False)
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def compute_code_sha256(code: str) -> str:
    return hashlib.sha256(code.encode("utf-8")).hexdigest()


@dataclass(frozen=True)
class AssistantWorkflowMeta:
    name: str
    path: Path
    description: str
    created_at: str
    provider: str
    model: str
    schema_signature: str


@dataclass(frozen=True)
class AssistantWorkflow:
    name: str
    description: str
    created_at: str
    instruction: str
    mode: str
    provider: str
    model: str
    code: str
    source_schema_signature: str
    exact_cache_key: str
    code_sha256: str
    path: Path | None = None

    def verify_integrity(self) -> bool:
        return bool(self.code.strip()) and compute_code_sha256(self.code) == self.code_sha256

    def matches_schema(self, profiles: list[WorkbookProfile]) -> bool:
        return compute_schema_signature(profiles) == self.source_schema_signature

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": ASSISTANT_WORKFLOW_SCHEMA,
            "name": self.name,
            "description": self.description,
            "created_at": self.created_at,
            "instruction": self.instruction,
            "mode": self.mode,
            "provider": self.provider,
            "model": self.model,
            "code": self.code,
            "source_schema_signature": self.source_schema_signature,
            "exact_cache_key": self.exact_cache_key,
            "code_sha256": self.code_sha256,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any], *, path: Path | None = None) -> AssistantWorkflow:
        if data.get("schema_version") != ASSISTANT_WORKFLOW_SCHEMA:
            raise ValueError("Versione workflow assistente non supportata.")
        return cls(
            name=str(data["name"]),
            description=str(data.get("description") or ""),
            created_at=str(data.get("created_at") or ""),
            instruction=str(data["instruction"]),
            mode=str(data.get("mode") or "new_workbook"),
            provider=str(data.get("provider") or ""),
            model=str(data.get("model") or ""),
            code=str(data["code"]),
            source_schema_signature=str(data["source_schema_signature"]),
            exact_cache_key=str(data.get("exact_cache_key") or ""),
            code_sha256=str(data["code_sha256"]),
            path=path,
        )


def save_assistant_workflow(
    *,
    name: str,
    instruction: str,
    mode: str,
    provider: str,
    model: str,
    code: str,
    profiles: list[WorkbookProfile],
    workflows_dir: Path,
    description: str = "",
    filename_stem: str | None = None,
) -> Path:
    """Persist a verified AI-generated Python script as a reusable workflow."""
    workflows_dir.mkdir(parents=True, exist_ok=True)
    slug = filename_stem or _slugify(name)
    out_path = workflows_dir / f"{slug}.v06.workflow.json"
    wf = AssistantWorkflow(
        name=name.strip() or slug,
        description=description.strip(),
        created_at=dt.datetime.now(dt.UTC).isoformat(timespec="seconds"),
        instruction=instruction.strip(),
        mode=mode,
        provider=provider,
        model=model,
        code=code,
        source_schema_signature=compute_schema_signature(profiles),
        exact_cache_key=compute_exact_cache_key(instruction, profiles, mode),
        code_sha256=compute_code_sha256(code),
        path=out_path,
    )
    with NamedTemporaryFile(dir=workflows_dir, delete=False, mode="w", encoding="utf-8") as tmp:
        tmp_path = Path(tmp.name)
    try:
        text_out = json.dumps(wf.to_dict(), indent=2, ensure_ascii=False)
        tmp_path.write_text(text_out, encoding="utf-8")
        tmp_path.replace(out_path)
    finally:
        tmp_path.unlink(missing_ok=True)
    return out_path


def load_assistant_workflow(path: Path) -> AssistantWorkflow:
    raw = json.loads(Path(path).read_text(encoding="utf-8"))
    if not isinstance(raw, dict):
        raise ValueError(f"File workflow non valido: {path}")
    wf = AssistantWorkflow.from_dict(raw, path=Path(path))
    if not wf.verify_integrity():
        raise ValueError(f"Integrità del workflow non valida: {path}")
    return wf


def list_assistant_workflows(workflows_dir: Path) -> list[AssistantWorkflowMeta]:
    if not workflows_dir.exists():
        return []
    items: list[AssistantWorkflowMeta] = []
    for p in sorted(workflows_dir.glob("*.v06.workflow.json")):
        try:
            wf = load_assistant_workflow(p)
            items.append(
                AssistantWorkflowMeta(
                    name=wf.name,
                    path=p,
                    description=wf.description,
                    created_at=wf.created_at,
                    provider=wf.provider,
                    model=wf.model,
                    schema_signature=wf.source_schema_signature,
                )
            )
        except Exception:
            continue
    return items


def load_cached_script(key: str, cache_dir: Path) -> AssistantWorkflow | None:
    candidate = cache_dir / f"{key}.v06.workflow.json"
    if not candidate.is_file():
        return None
    try:
        wf = load_assistant_workflow(candidate)
    except (OSError, ValueError, KeyError, TypeError):
        return None
    return wf if wf.exact_cache_key == key else None
