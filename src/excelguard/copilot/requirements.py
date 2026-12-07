"""Instruction coverage and independent comparison with the executable plan."""

from __future__ import annotations

import hashlib
import json
import re
from collections.abc import Iterable
from typing import Any

from excelguard.copilot.models import (
    Ambiguity,
    AmbiguitySeverity,
    ExecutionPlan,
    OperationSpec,
    WorkbookProfile,
)
from excelguard.copilot.models import (
    OperationType as Op,
)
from excelguard.copilot.profiler import normalize_text_key


def uses_reviewed_report(plan: ExecutionPlan) -> bool:
    return plan.interpretation_source.startswith(("structured_ollama:", "structured_groq:"))


def structured_plan_digest(plan: ExecutionPlan) -> str:
    """Bind the semantic review to this request, workbook, and compiled operations."""
    data = {
        "instruction": plan.raw_instruction,
        "sources": [str(path) for path in plan.source_workbooks],
        "tables": plan.source_tables,
        "mode": plan.mode,
        "operations": [operation.to_dict() for operation in plan.operations],
    }
    return hashlib.sha256(json.dumps(data, sort_keys=True).encode()).hexdigest()

# These cues detect missing actions. Parameter extraction stays in the planner.
_ACTIONS = {
    Op.FILTER_ROWS: r"\b(?:filtra(?:re|ndo)?|filtraggio|filter(?:ing)?|retain|keep only|"
    r"mantieni solo|tieni solo|esclud\w*|exclude|excluding|includi|include|limit to)\b",
    Op.CALCULATE_COLUMN: r"\b(?:calcol\w*|compute|calculate|moltiplic\w*|multiply|"
    r"dividi|divide|sottrai|subtract|new column|nuova colonna)\b",
    Op.GROUP_AGGREGATE: r"\b(?:raggrupp\w*|aggreg\w*|group by|riepilogo|summary|"
    r"summarize|per mese|by month|per anno|by year|12 months|12 mesi)\b",
    Op.DEDUPLICATE: r"\b(?:dedup\w*|(?:rimuovi|elimina) duplicati|remove duplicates)\b",
    Op.CLEAN_DATA: r"\b(?:pulisci|trim|clean (?:data|whitespace)|normalizza)\b",
    Op.SORT_ROWS: r"\b(?:ordina|ordinamento|sort)\b",
    Op.SELECT_COLUMNS: (
        r"\b(?:seleziona|mantieni|select|keep)(?: solo| only)? (?:le )?(?:colonne|columns)\b"
    ),
    Op.MERGE_WORKBOOKS: r"\b(?:unisci|accoda|riconcilia|incrocia|merge|append|join|reconcile)\b",
    Op.CREATE_SHEET: r"\b(?:crea|genera|create|generate|write|export)\b[^.;\n]{0,40}"
    r"\b(?:fogli[oi]|sheet[s]?|workbook|cartella)\b",
    Op.ADD_CHART: r"\b(?:grafic[oi]|chart)\b",
    Op.ADD_PIVOT: r"\bpivot\b",
}

_UNSUPPORTED = re.compile(
    r"\b(?:traspon\w*|transpose|regressione|regression|forecast|previsione|"
    r"mail merge|merge cells|unisci celle|conditional formatting|formattazione condizionale|"
    r"hide (?:rows|columns|sheets)|nascondi|password|proteggi|protect|solver|"
    r"image|immagine|screenshot|corr(?:elation|elazione)|median|mediana|"
    r"conditional sum|sumif|countif|vlookup|xlookup|cerca vert|"
    r"delete (?:sheet|column|row)|elimina (?:foglio|colonna|riga))\b",
    re.I,
)

_UNMATCHED_ACTION = re.compile(
    r"(?:^|[.;\n]|,\s*|\b(?:and|e|poi|then|also|inoltre)\s+)\s*"
    r"(?:please\s+|per favore\s+)?(?P<verb>analizza|analyze|identify|trova|find|"
    r"rimuovi|elimina|remove|delete|converti|convert|sostituisci|replace|"
    r"rinomina|rename|inserisci|insert|aggiungi|add|genera|generate|crea|create|"
    r"esporta|export|fai|make|mostra|show|restituisci|return)\b(?P<rest>[^.;\n,]*)",
    re.I,
)


def check_instruction_coverage(
    instruction: str, operations: Iterable[OperationSpec]
) -> list[Ambiguity]:
    """Fail closed for recognizable requests that did not produce an operation."""
    ops = tuple(operations)
    types = {op.op for op in ops}
    text = normalize_text_key(instruction)
    issues = []
    for op, pattern in _ACTIONS.items():
        if op in types or not re.search(pattern, text):
            continue
        if op == Op.FILTER_ROWS and re.search(r"\b(?:keep|mantieni) only? columns\b", text):
            continue
        if op == Op.CALCULATE_COLUMN and re.search(
            r"\b(?:formula.based totals|totali con formul[ae])\b", text
        ):
            if any(item.params.get("totals_row") for item in ops if item.op == Op.CREATE_SHEET):
                continue
        issues.append(
            Ambiguity(
                "UNPLANNED_ACTION",
                AmbiguitySeverity.BLOCKING,
                f"Istruzione senza un'operazione verificabile: {op.value}.",
                field=op.value,
            )
        )
    filters = [rule for op in ops if op.op is Op.FILTER_ROWS for rule in op.params.get("rules", [])]
    if re.search(
        r"\b(?:filtra|filter|include|includi|solo|only)\b[^.\n]{0,40}\bcategor\w*\b",
        instruction,
        re.I,
    ):
        if not any(
            rule.get("kind") in ("category_include", "category_exclude") for rule in filters
        ):
            issues.append(
                Ambiguity(
                    "MISSING_CATEGORY_FILTER",
                    AmbiguitySeverity.BLOCKING,
                    "Indica le categorie da filtrare e la colonna che le contiene.",
                )
            )
    for bad in dict.fromkeys(match.group(0) for match in _UNSUPPORTED.finditer(text)):
        issues.append(
            Ambiguity(
                "UNSUPPORTED_ACTION",
                AmbiguitySeverity.BLOCKING,
                f"Operazione non supportata: {bad}.",
                field=bad,
            )
        )
    for match in _UNMATCHED_ACTION.finditer(instruction):
        fragment = normalize_text_key(f"{match['verb']} {match['rest']}")
        known = any(re.search(pattern, fragment) for pattern in _ACTIONS.values())
        output = bool(
            re.search(
                r"\b(?:output|result|risultat\w*|workbook|formattat\w*|formatted|"
                r"excel|filtered records|record filtrat\w*|dati filtrat\w*|detail|dettagli\w*|"
                r"totals|totali)\b",
                fragment,
            )
        )
        if not known and not output:
            issues.append(
                Ambiguity(
                    "UNINTERPRETED_CLAUSE",
                    AmbiguitySeverity.BLOCKING,
                    f"Istruzione da chiarire: {match.group(0).strip(' ,.;')}.",
                    field=fragment,
                )
            )
    if not ops or (types == {Op.CREATE_SHEET} and not re.search(_ACTIONS[Op.CREATE_SHEET], text)):
        issues.append(
            Ambiguity(
                "MISSING_INTENT",
                AmbiguitySeverity.BLOCKING,
                "Le istruzioni non descrivono una copia o trasformazione verificabile.",
            )
        )
    return issues


def _normalized_filter(rule: dict[str, Any]) -> dict[str, Any]:
    normalized = {key: value for key, value in rule.items() if value is not None and value != []}
    for key in ("values", "undefined_values"):
        if key in normalized:
            normalized[key] = sorted(value.strip().casefold() for value in normalized[key])
    for key in ("include_years", "exclude_years", "exclude_months"):
        if key in normalized:
            normalized[key] = sorted(normalized[key])
    if normalized.get("include_blanks") is True:
        normalized.pop("include_blanks")
    if normalized.get("include_undefined") is False:
        normalized.pop("include_undefined")
    return normalized


_NUMERIC_PHRASES = {
    "no less than": ">=",
    "at least": ">=",
    "almeno": ">=",
    "no more than": "<=",
    "at most": "<=",
    "al massimo": "<=",
    "under": "<",
    "below": "<",
    "over": ">",
    "above": ">",
}


def audit_literal_thresholds(
    instruction: str, profiles: list[WorkbookProfile], filters: list[dict[str, Any]]
) -> list[str]:
    phrases = "|".join(re.escape(phrase) for phrase in _NUMERIC_PHRASES)
    issues = []
    for profile in profiles:
        sheet = profile.primary_sheet
        if sheet is None:
            continue
        for column in sheet.columns:
            if column.inferred_type != "number":
                continue
            query = re.compile(
                rf"(?<!\w){re.escape(column.name)}\s*(?:is\s+|sia\s+)?"
                rf"({phrases})\s+(-?\d+(?:[.,]\d+)?)",
                re.I,
            )
            for match in query.finditer(instruction):
                expected = {
                    "kind": "numeric_compare",
                    "column": column.name,
                    "operator": _NUMERIC_PHRASES[match[1].casefold()],
                    "value": float(match[2].replace(",", ".")),
                }
                if not any(all(rule.get(key) == value for key, value in expected.items())
                           for rule in filters):
                    operator, value = expected["operator"], expected["value"]
                    issues.append(f"Il filtro richiesto è {column.name} {operator} {value:g}.")
    return issues


def audit_original_instruction(plan: ExecutionPlan, profiles: list[WorkbookProfile]) -> list[str]:
    """Verify that executable operations match the reviewed instruction and source."""
    if uses_reviewed_report(plan):
        if plan.review_digest != structured_plan_digest(plan):
            return ["Il piano è cambiato dopo la revisione. Genera una nuova anteprima."]
        return []
    from excelguard.copilot.parser import parse_instructions

    if not plan.raw_instruction.strip():
        return ["Il piano è privo dell'istruzione originale da verificare."]
    if plan.unsupported_requests:
        return list(plan.unsupported_requests)
    errors = [
        item.message for item in check_instruction_coverage(plan.raw_instruction, plan.operations)
    ]
    requested_sheets = re.search(
        r"\b(due|two|2)\s+(?:formatted\s+)?(?:fogli|sheets)\b", plan.raw_instruction, re.I
    )
    if requested_sheets and sum(op.op is Op.CREATE_SHEET for op in plan.operations) != 2:
        errors.append("La richiesta specifica due fogli di output.")
    reference = parse_instructions(
        plan.raw_instruction, profiles, mode_override=plan.mode, check_coverage=False
    )
    actual = plan.operations
    original_filters = [
        _normalized_filter(rule)
        for op in reference.operations
        if op.op == Op.FILTER_ROWS
        for rule in op.params["rules"]
    ]
    actual_filters = [
        _normalized_filter(rule)
        for op in actual
        if op.op == Op.FILTER_ROWS
        for rule in op.params["rules"]
    ]
    errors.extend(audit_literal_thresholds(plan.raw_instruction, profiles, actual_filters))
    for rule in original_filters:
        if rule not in actual_filters:
            errors.append(
                f"Criterio originale mancante o modificato: {rule['column']} ({rule['kind']})."
            )
    if original_filters and any(rule not in original_filters for rule in actual_filters):
        errors.append("Il piano aggiunge criteri di filtro non richiesti.")

    for required in reference.operations:
        if required.op is Op.FILTER_ROWS:
            continue
        candidates = [op for op in actual if op.op == required.op]
        params = required.params
        if required.op is Op.CALCULATE_COLUMN:
            keys = ("target_column", "formula_type", "expression", "mapping", "category_column")
        elif required.op is Op.GROUP_AGGREGATE:
            keys = (
                "granularity",
                "group_by",
                "include_count",
                "fill_years",
                "undefined_group_label",
                "undefined_values",
                "include_blanks",
                "aggregations",
            )
        elif required.op is Op.CREATE_SHEET:
            keys = ("dataset", "formatted", "totals_row")
        elif required.op is Op.ADD_CHART:
            keys = ("sheet_name", "chart_type")
        elif required.op is Op.ADD_PIVOT:
            keys = ("source_sheet", "target_sheet", "row_field", "value_field")
        else:
            keys = tuple(params)
        if not any(_covers_params(item.params, params, keys) for item in candidates):
            errors.append(f"Requisito originale mancante o modificato: {required.description}.")
    return list(dict.fromkeys(errors))


def _covers_params(actual: dict[str, Any], expected: dict[str, Any], keys: tuple[str, ...]) -> bool:
    for key in keys:
        if key not in expected:
            continue
        value = actual.get(key, {"totals_row": False, "formatted": True}.get(key))
        if key == "expression" and isinstance(value, str):
            if re.sub(r"\s+", "", value).lstrip("=") == re.sub(r"\s+", "", expected[key]).lstrip(
                "="
            ):
                continue
        if value != expected[key]:
            return False
    return True
