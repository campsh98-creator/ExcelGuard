"""JSON rules configuration loader and validator for ExcelGuard."""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from excelguard.models import (
    DataValidationRule,
    FormulaColumnRule,
    PivotExpectationRule,
    RulesConfig,
)

VALID_TYPES = {"number", "integer", "string", "date", None}
VALID_CASES = {"upper", "lower", "title", None}


class RulesConfigError(ValueError):
    """Raised when a rules JSON file is malformed or invalid."""


def _as_optional_float(value: Any, field_name: str) -> float | None:
    if value is None:
        return None
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise RulesConfigError(f"Campo '{field_name}' deve essere numerico.")
    return float(value)


def load_rules(path: Path | None) -> RulesConfig:
    """Load and strictly validate an optional JSON rules file."""
    if path is None:
        return RulesConfig()

    if not path.exists():
        raise RulesConfigError(f"File regole non trovato: {path}")

    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise RulesConfigError(f"JSON regole non valido ({path}): {exc}") from exc

    if not isinstance(raw, dict):
        raise RulesConfigError("Il file regole JSON deve contenere un oggetto radice.")

    formula_rules: list[FormulaColumnRule] = []
    for idx, item in enumerate(raw.get("formula_columns", [])):
        if not isinstance(item, dict):
            raise RulesConfigError(f"formula_columns[{idx}] deve essere un oggetto.")
        sheet = str(item.get("sheet", "")).strip()
        column = str(item.get("column", "")).strip().upper()
        template = str(item.get("template", "")).strip()
        start_row = int(item.get("start_row", 2))
        end_row = item.get("end_row")
        if not sheet or not column or not template.startswith("="):
            raise RulesConfigError(
                f"formula_columns[{idx}] richiede 'sheet', 'column' e 'template' con '='."
            )
        formula_rules.append(
            FormulaColumnRule(
                sheet=sheet,
                column=column,
                start_row=start_row,
                template=template,
                end_row=int(end_row) if end_row is not None else None,
            )
        )

    dv_rules: list[DataValidationRule] = []
    for idx, item in enumerate(raw.get("data_validations", [])):
        if not isinstance(item, dict):
            raise RulesConfigError(f"data_validations[{idx}] deve essere un oggetto.")
        sheet = str(item.get("sheet", "")).strip()
        column = str(item.get("column", "")).strip().upper()
        if not sheet or not column:
            raise RulesConfigError(f"data_validations[{idx}] richiede 'sheet' e 'column'.")
        value_type = item.get("type")
        if value_type not in VALID_TYPES:
            raise RulesConfigError(
                f"data_validations[{idx}].type '{value_type}' non valido."
            )
        normalize_case = item.get("normalize_case")
        if normalize_case not in VALID_CASES:
            raise RulesConfigError(
                f"data_validations[{idx}].normalize_case '{normalize_case}' non valido."
            )
        regex_val = item.get("regex")
        if regex_val is not None:
            try:
                re.compile(str(regex_val))
            except re.error as exc:
                raise RulesConfigError(
                    f"data_validations[{idx}].regex non valida: {exc}"
                ) from exc
        allowed = tuple(str(v) for v in item.get("allowed_values", []))
        dv_rules.append(
            DataValidationRule(
                sheet=sheet,
                column=column,
                start_row=int(item.get("start_row", 2)),
                required=bool(item.get("required", False)),
                value_type=value_type,
                min_value=_as_optional_float(item.get("min"), f"data_validations[{idx}].min"),
                max_value=_as_optional_float(item.get("max"), f"data_validations[{idx}].max"),
                allowed_values=allowed,
                regex=str(regex_val) if regex_val is not None else None,
                trim_whitespace=bool(item.get("trim_whitespace", False)),
                normalize_case=normalize_case,
            )
        )

    pivot_rules: list[PivotExpectationRule] = []
    for idx, item in enumerate(raw.get("pivot_expectations", [])):
        if not isinstance(item, dict):
            raise RulesConfigError(f"pivot_expectations[{idx}] deve essere un oggetto.")
        pname = str(item.get("pivot_name", "")).strip()
        if not pname:
            raise RulesConfigError(f"pivot_expectations[{idx}] richiede 'pivot_name'.")
        filters_raw = item.get("expected_page_filters", {})
        if not isinstance(filters_raw, dict):
            raise RulesConfigError(
                f"pivot_expectations[{idx}].expected_page_filters deve essere un oggetto."
            )
        pivot_rules.append(
            PivotExpectationRule(
                pivot_name=pname,
                target_sheet=str(item["target_sheet"]).strip()
                if item.get("target_sheet")
                else None,
                expected_page_filters={str(k): str(v) for k, v in filters_raw.items()},
                auto_expand_source=bool(item.get("auto_expand_source", True)),
                refresh=bool(item.get("refresh", True)),
            )
        )

    return RulesConfig(
        formula_columns=tuple(formula_rules),
        data_validations=tuple(dv_rules),
        pivot_expectations=tuple(pivot_rules),
        fix_inconsistent_formulas=bool(raw.get("fix_inconsistent_formulas", False)),
        auto_expand_pivots=bool(raw.get("auto_expand_pivots", True)),
        refresh_pivots=bool(raw.get("refresh_pivots", True)),
    )
