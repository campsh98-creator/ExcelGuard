"""Reusable Copilot workflow storage, loading, rebinding, and built-in templates."""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import re
from dataclasses import dataclass, replace
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import Any

from excelguard.copilot.models import Ambiguity, AmbiguitySeverity, ExecutionPlan, WorkbookProfile
from excelguard.copilot.parser import validate_plan
from excelguard.copilot.profiler import choose_source_sheets
from excelguard.copilot.requirements import structured_plan_digest, uses_reviewed_report

WORKFLOW_SCHEMA_VERSION = "1.0"

BUILTIN_TEMPLATES: dict[str, str] = {
    "Riepilogo Mensile + Date Non Definite (IT)": (
        "Filtra le categorie desiderate ed escludi eventuali periodi passati. "
        "Includi le date non definite in un gruppo dedicato. "
        "Calcola le quantità con il moltiplicatore configurato, genera i record filtrati "
        "e crea un riepilogo mensile formattato con totali."
    ),
    "Monthly Summary + Undefined Dates (EN)": (
        "Filter target categories and exclude prior period. "
        "Include undefined dates in an undefined-date group. "
        "Compute calculated quantities using the multiplier and create a formatted monthly summary."
    ),
    "Pulizia e Deduplica (IT)": (
        "Pulisci gli spazi superflui, rimuovi i duplicati e ordina i dati."
    ),
    "Riconciliazione 2 Workbook (IT)": (
        "Riconcilia i due workbook confrontando i valori sulle righe corrispondenti."
    ),
}


@dataclass(frozen=True)
class WorkflowMeta:
    name: str
    path: Path
    description: str
    created_at: str
    language: str
    operation_count: int


@dataclass(frozen=True)
class SavedWorkflow:
    name: str
    description: str
    created_at: str
    plan: ExecutionPlan
    path: Path | None = None


def _slugify(name: str) -> str:
    slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", name.strip()).strip("_").lower()
    return slug or "workflow"


def save_workflow(
    plan: ExecutionPlan,
    name: str,
    workflows_dir: Path,
    description: str = "",
) -> Path:
    """Save a validated ExecutionPlan as a reusable JSON workflow."""
    workflows_dir.mkdir(parents=True, exist_ok=True)
    slug = _slugify(name)
    out_path = workflows_dir / f"{slug}.workflow.json"
    payload: dict[str, Any] = {
        "schema_version": WORKFLOW_SCHEMA_VERSION,
        "name": name.strip() or slug,
        "description": description.strip(),
        "created_at": dt.datetime.now(dt.UTC).isoformat(timespec="seconds"),
        "plan": plan.to_dict(),
    }
    with NamedTemporaryFile(dir=workflows_dir, delete=False, mode="w", encoding="utf-8") as file:
        temporary = Path(file.name)
    try:
        temporary.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
        temporary.replace(out_path)
    finally:
        temporary.unlink(missing_ok=True)
    return out_path


def verified_cache_key(instruction: str, profiles: list[WorkbookProfile], mode: str) -> str:
    bindings = [(str(profile.path), profile.sha256, profile.selected_sheet) for profile in profiles]
    payload = json.dumps(["v05", instruction, bindings, mode], ensure_ascii=False)
    return hashlib.sha256(payload.encode()).hexdigest()


def load_verified_cache(key: str, cache_dir: Path) -> ExecutionPlan | None:
    try:
        plan = load_workflow(cache_dir / f"{key}.workflow.json").plan
    except (OSError, ValueError, TypeError, KeyError):
        return None
    if uses_reviewed_report(plan) and plan.review_digest == structured_plan_digest(plan):
        return replace(plan, warnings=("Workflow verificato riutilizzato in locale.",))
    return None


def load_workflow(path: Path) -> SavedWorkflow:
    """Load a saved reusable workflow from disk."""
    raw = json.loads(Path(path).read_text(encoding="utf-8"))
    if not isinstance(raw, dict) or "plan" not in raw:
        raise ValueError(f"File workflow non valido: {path}")
    plan = ExecutionPlan.from_dict(raw["plan"])
    return SavedWorkflow(
        name=str(raw.get("name") or Path(path).stem),
        description=str(raw.get("description") or ""),
        created_at=str(raw.get("created_at") or ""),
        plan=plan,
        path=Path(path),
    )


def list_workflows(workflows_dir: Path) -> list[WorkflowMeta]:
    """List all saved workflows in workflows_dir sorted newest/alphabetically."""
    if not workflows_dir.exists():
        return []
    items: list[WorkflowMeta] = []
    for p in sorted(workflows_dir.glob("*.workflow.json")):
        try:
            wf = load_workflow(p)
            items.append(
                WorkflowMeta(
                    name=wf.name,
                    path=p,
                    description=wf.description,
                    created_at=wf.created_at,
                    language=wf.plan.language,
                    operation_count=len(wf.plan.operations),
                )
            )
        except Exception:
            continue
    return items


def rebind_workflow_to_workbooks(
    workflow: SavedWorkflow,
    profiles: list[WorkbookProfile],
    *,
    mode_override: str | None = None,
) -> ExecutionPlan:
    """Attach new input workbooks to a saved workflow and re-validate against their schemas."""
    old = workflow.plan
    structured = uses_reviewed_report(old)
    if structured and old.review_digest != structured_plan_digest(old):
        raise ValueError("Il workflow salvato non corrisponde al piano verificato.")
    if structured and len(profiles) == 1 and len(old.source_tables) == 1:
        sheet = old.source_tables[0][0]
        if profiles[0].selected_sheet is None:
            profiles = [replace(profiles[0], selected_sheet=sheet)]
    profiles, uncertain = choose_source_sheets(profiles, old.raw_instruction)
    source_paths = tuple(p.path for p in profiles)
    out_name = f"{profiles[0].path.stem}_Copilot.xlsx" if profiles else old.output_filename
    rebound = ExecutionPlan(
        plan_id=old.plan_id,
        mode=mode_override or old.mode,
        source_workbooks=source_paths,
        output_filename=out_name,
        language=old.language,
        operations=old.operations,
        ambiguities=tuple(
            Ambiguity(
                "AMBIGUOUS_SOURCE_SHEET",
                AmbiguitySeverity.BLOCKING,
                f"Seleziona il foglio dati per {workbook}: {', '.join(names)}.",
                candidates=names,
            )
            for workbook, names in uncertain
        ),
        unsupported_requests=old.unsupported_requests,
        interpretation_source=(
            old.interpretation_source if structured else f"workflow:{workflow.name}"
        ),
        raw_instruction=old.raw_instruction,
        warnings=(),
        review_digest=old.review_digest,
    )
    rebound = validate_plan(rebound, profiles)
    if structured and not rebound.has_blocking_ambiguities:
        if [item[0] for item in rebound.source_tables] != [item[0] for item in old.source_tables]:
            raise ValueError("Il workflow richiede il foglio sorgente già verificato.")
        rebound = replace(rebound, review_digest=structured_plan_digest(rebound))
    return rebound
