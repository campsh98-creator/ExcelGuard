"""Structured inference over a pinned, proxy-free local Ollama connection."""

from __future__ import annotations

import json
import shutil
import time
import urllib.parse
import urllib.request
from dataclasses import dataclass, replace
from typing import Any

from excelguard.copilot.models import (
    Ambiguity,
    AmbiguitySeverity,
    ExecutionPlan,
    OperationType,
    WorkbookProfile,
)
from excelguard.copilot.parser import parse_instructions, validate_plan
from excelguard.copilot.profiler import choose_source_sheets
from excelguard.copilot.requirements import audit_original_instruction

LOCAL_MODELS = ("gpt-oss:20b", "qwen3-coder:30b", "qwen3.5:4b")
_LOOPBACK_HOSTS = frozenset({"127.0.0.1", "localhost", "::1"})
_DEFAULT_URL = "http://127.0.0.1:11434"


@dataclass(frozen=True)
class LocalLLMStatus:
    available: bool
    binary_found: bool
    server_reachable: bool
    runtime: str
    models: tuple[str, ...]
    detail: str


class _NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *_args: Any, **_kwargs: Any) -> None:
        return None


_LOCAL_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}), _NoRedirect())


def _ensure_loopback_url(base_url: str) -> str:
    parsed = urllib.parse.urlparse(base_url)
    if (
        parsed.scheme != "http"
        or parsed.hostname not in _LOOPBACK_HOSTS
        or parsed.username
        or parsed.password
        or parsed.path not in ("", "/")
        or parsed.query
        or parsed.fragment
    ):
        raise ValueError("Connessioni esterne bloccate: API HTTP su loopback locale richiesta.")
    host = "[::1]" if parsed.hostname == "::1" else "127.0.0.1"
    return f"http://{host}:{parsed.port or 11434}"


def _read_json(req: urllib.request.Request, timeout: float) -> dict[str, Any]:
    with _LOCAL_OPENER.open(req, timeout=timeout) as response:
        payload = json.loads(response.read(4 * 1024 * 1024))
    if not isinstance(payload, dict):
        raise ValueError("Risposta JSON Ollama non valida.")
    return payload


def detect_local_llm(*, probe_server: bool = False, timeout: float = 2.0) -> LocalLLMStatus:
    binary_found = shutil.which("ollama") is not None
    if not probe_server:
        return LocalLLMStatus(
            binary_found,
            binary_found,
            False,
            "ollama" if binary_found else "none",
            (),
            "Ollama locale: verifica il server o seleziona un modello per usarlo.",
        )
    try:
        req = urllib.request.Request(f"{_ensure_loopback_url(_DEFAULT_URL)}/api/tags")
        entries = _read_json(req, timeout).get("models", [])
        installed = {item.get("name") for item in entries if isinstance(item, dict)}
        models = tuple(name for name in LOCAL_MODELS if name in installed)
        return LocalLLMStatus(
            bool(models),
            binary_found,
            True,
            "ollama",
            models,
            f"Ollama locale: {', '.join(models)}."
            if models
            else "Nessun modello locale supportato installato.",
        )
    except (OSError, ValueError) as exc:
        return LocalLLMStatus(
            False,
            binary_found,
            False,
            "ollama",
            (),
            f"Server Ollama locale non raggiungibile: {exc}",
        )


def _schema_summary_for_llm(profiles: list[WorkbookProfile]) -> list[dict[str, Any]]:
    return [
        {
            "workbook": profile.path.name,
            "sheet": sheet.name,
            "header_row": sheet.header_row,
            "row_count": sheet.row_count,
            "columns": [
                {"name": col.name, "type": col.inferred_type, "years": list(col.years)}
                for col in sheet.columns
            ],
        }
        for profile in profiles
        if (sheet := profile.primary_sheet) is not None
    ]


_PLAN_SCHEMA = {
    "type": "object",
    "required": ["operations", "ambiguities", "unsupported_requests"],
    "properties": {
        "operations": {
            "type": "array",
            "items": {
                "type": "object",
                "required": ["op", "params"],
                "properties": {
                    "op": {"type": "string", "enum": [op.value for op in OperationType]},
                    "params": {"type": "object", "additionalProperties": True},
                    "description": {"type": "string"},
                    "target_dataset": {"type": "string"},
                    "output_dataset": {"type": ["string", "null"]},
                },
            },
        },
        "ambiguities": {
            "type": "array",
            "items": {
                "type": "object",
                "required": ["code", "severity", "message"],
                "properties": {
                    "code": {"type": "string"},
                    "severity": {"enum": ["WARNING", "BLOCKING"]},
                    "message": {"type": "string"},
                },
            },
        },
        "unsupported_requests": {"type": "array", "items": {"type": "string"}},
    },
}

_TOOL_GUIDE = """\
Read the full Italian or English instruction and emit a complete Excel plan.
Only use the listed operations and their parameters. No code, I/O, or external references.
Use exact source column names. Dataset main starts with the bound table(s).
FILTER_ROWS: rules ANDed, each with column and kind. category_include/category_exclude: values
list (OR within a list); numeric_compare: operator and value; date_filter: include_years,
exclude_years, exclude_months, exclude_ranges, date_from, date_to, include_undefined,
undefined_values (explicit strings only), include_blanks (false to exclude blanks).
CALCULATE_COLUMN: target_column, formula_type=expression, expression using column names and
arithmetic + - * /; or formula_type=category_multiplier_map, category_column, mapping,
default_multiplier. Use a new target for arithmetic.
GROUP_AGGREGATE: granularity=column/month/year, group_by list, group_column_label, count_label,
include_count, undefined_group_label, undefined_values, include_blanks, fill_years (all 12
months for those years), aggregations list of {column,func,alias} using sum, avg, min, max, count,
or count_nonblank.
Set output_dataset="summary". CREATE_SHEET: sheet_name, dataset, formatted, totals_row,
highlight_undefined. ADD_CHART: sheet_name, chart_type (bar/pie/line), title.
ADD_PIVOT: source_sheet, target_sheet, pivot_name, row_field, value_field.
SELECT_COLUMNS: columns. CLEAN_DATA: trim_whitespace, drop_empty_rows, normalize_case.
DEDUPLICATE: columns, keep(first/last). SORT_ROWS: by list of {column,descending}.
MERGE_WORKBOOKS: strategy (append/inner_join/left_join/reconcile), key_column.
Write ordered operations, including output sheets and any requested totals. Report ambiguous or
unsupported actions in the appropriate list. Validate any recognized draft against the full user
request and complete it where possible. Retain exact parameter values that match the request.
"""


def _normalize_model_filters(operations: list[Any]) -> None:
    """Accept the numeric discriminator wrapper emitted by Qwen and validate the flat rule."""
    for operation in operations:
        if not isinstance(operation, dict) or operation.get("op") != "FILTER_ROWS":
            continue
        params = operation.get("params")
        rules = params.get("rules") if isinstance(params, dict) else None
        if not isinstance(rules, list):
            continue
        for rule in rules:
            if not isinstance(rule, dict) or rule.get("kind") != "numeric_compare":
                continue
            nested = rule.get("numeric_compare")
            if (
                isinstance(nested, dict)
                and set(nested) == {"operator", "value"}
                and not {"operator", "value"}.intersection(rule)
            ):
                rule.pop("numeric_compare")
                rule.update(nested)


def interpret_with_local_llm(
    instruction_text: str,
    profiles: list[WorkbookProfile],
    *,
    model: str,
    base_url: str = _DEFAULT_URL,
    timeout: float = 300.0,
    mode_override: str | None = None,
    feedback: str = "",
) -> ExecutionPlan:
    """Ask the selected installed model for an allowlisted plan and validate the response."""
    safe_base = _ensure_loopback_url(base_url)
    if model not in LOCAL_MODELS:
        raise ValueError(f"Modello Ollama locale non supportato: {model!r}.")
    profiles, uncertain = choose_source_sheets(profiles, instruction_text)
    reference = parse_instructions(instruction_text, profiles, mode_override=mode_override)
    if uncertain:
        return replace(
            reference,
            ambiguities=(
                *reference.ambiguities,
                *(
                    Ambiguity(
                        "AMBIGUOUS_SOURCE_SHEET",
                        AmbiguitySeverity.BLOCKING,
                        f"Seleziona il foglio dati per {workbook}: {', '.join(names)}.",
                    )
                    for workbook, names in uncertain
                ),
            ),
        )
    if reference.unsupported_requests:
        return reference

    draft = [
        {key: value for key, value in op.to_dict().items() if value is not None}
        for op in reference.operations
    ]
    content = json.dumps(
        {
            "selected_tables": _schema_summary_for_llm(profiles),
            "request": instruction_text,
            "recognized_draft": draft,
            "feedback_from_checks": feedback,
        },
        ensure_ascii=False,
    )
    options: dict[str, Any] = {
        "model": model,
        "stream": False,
        "format": _PLAN_SCHEMA,
        "options": {"temperature": 0, "num_ctx": 8192, "num_predict": 3500},
        "keep_alive": "5m",
        "messages": [
            {"role": "system", "content": _TOOL_GUIDE},
            {"role": "user", "content": content},
        ],
    }
    if model == "gpt-oss:20b":
        options["think"] = "low"
    elif model == "qwen3.5:4b":
        options["think"] = False
    req = urllib.request.Request(
        f"{safe_base}/api/chat",
        data=json.dumps(options).encode(),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    started = time.perf_counter()
    response = _read_json(req, timeout)
    elapsed = time.perf_counter() - started
    if response.get("done_reason") == "length":
        raise ValueError("Ollama ha raggiunto il limite di generazione del piano.")
    result = json.loads(response.get("message", {}).get("content") or "null")
    if not isinstance(result, dict) or not all(
        isinstance(result.get(key), list)
        for key in ("operations", "ambiguities", "unsupported_requests")
    ):
        raise ValueError("Ollama non ha restituito la struttura prevista per il piano.")
    _normalize_model_filters(result["operations"])
    plan = ExecutionPlan.from_dict(
        {
            **{key: result[key] for key in ("operations", "ambiguities", "unsupported_requests")},
            "source_workbooks": [str(profile.path) for profile in profiles],
            "mode": reference.mode,
            "language": reference.language,
            "output_filename": reference.output_filename,
            "interpretation_source": f"local_llm:{model}",
            "raw_instruction": instruction_text,
            "warnings": [
                f"Inferenza Ollama {model}: {elapsed:.2f} s, "
                f"{response.get('eval_count', 0)} token generati."
            ],
        }
    )
    plan = validate_plan(plan, profiles)
    if plan.has_blocking_ambiguities:
        return plan
    issues = audit_original_instruction(plan, profiles)
    return replace(
        plan,
        ambiguities=(
            *plan.ambiguities,
            *(
                Ambiguity("ORIGINAL_INSTRUCTION", AmbiguitySeverity.BLOCKING, item)
                for item in issues
            ),
        ),
    )


def plan_with_local_llm(
    instruction: str,
    profiles: list[WorkbookProfile],
    *,
    model: str,
    mode_override: str,
    feedback: str = "",
) -> ExecutionPlan:
    """Retry a rejected model plan once, with the deterministic validation findings."""
    try:
        plan = interpret_with_local_llm(
            instruction, profiles, model=model, mode_override=mode_override, feedback=feedback
        )
        if (
            feedback
            or not plan.has_blocking_ambiguities
            or plan.unsupported_requests
            or any(item.code == "AMBIGUOUS_SOURCE_SHEET" for item in plan.ambiguities)
        ):
            return plan
        notes = "\n".join(
            item.message for item in plan.ambiguities if item.severity == AmbiguitySeverity.BLOCKING
        )
        corrected = interpret_with_local_llm(
            instruction, profiles, model=model, mode_override=mode_override, feedback=notes
        )
        return replace(corrected, warnings=(*plan.warnings, *corrected.warnings))
    except (OSError, ValueError, TypeError, KeyError) as exc:
        reference = parse_instructions(instruction, profiles, mode_override=mode_override)
        return replace(
            reference,
            interpretation_source=f"local_llm:{model}",
            ambiguities=(
                *reference.ambiguities,
                Ambiguity(
                    "LOCAL_MODEL_ERROR",
                    AmbiguitySeverity.BLOCKING,
                    f"Inferenza Ollama non riuscita: {exc}",
                ),
            ),
        )
