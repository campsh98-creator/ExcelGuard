"""Allowlist executable plan parameters and dataset transitions."""

from __future__ import annotations

import math
import re
from typing import Any

from excelguard.copilot.models import ExecutionPlan, OperationSpec, WorkbookProfile
from excelguard.copilot.models import OperationType as Op
from excelguard.copilot.profiler import parse_date_value

INVALID_SHEET = re.compile(r"[\[\]:*?/\\\x00-\x1f]")

_ALLOWED_ARGS = {
    Op.SELECT_COLUMNS: {"columns"},
    Op.CLEAN_DATA: {"trim_whitespace", "drop_empty_rows", "normalize_case"},
    Op.DEDUPLICATE: {"columns", "keep"},
    Op.SORT_ROWS: {"by"},
    Op.FILTER_ROWS: {"rules"},
    Op.CALCULATE_COLUMN: {
        "target_column",
        "formula_type",
        "expression",
        "category_column",
        "mapping",
        "default_multiplier",
        "left_column",
        "right_column",
        "scalar",
    },
    Op.GROUP_AGGREGATE: {
        "group_by",
        "granularity",
        "group_column_label",
        "count_label",
        "include_count",
        "undefined_group_label",
        "aggregations",
        "fill_years",
        "undefined_values",
        "include_blanks",
        "blank_empty_average",
    },
    Op.MERGE_WORKBOOKS: {"strategy", "key_column"},
    Op.CREATE_SHEET: {
        "sheet_name", "dataset", "formatted", "totals_row", "highlight_undefined",
        "values_only", "total_label", "total_multipliers",
    },
    Op.ADD_CHART: {"sheet_name", "chart_type", "title"},
    Op.ADD_PIVOT: {"source_sheet", "target_sheet", "pivot_name", "row_field", "value_field"},
}
_FILTER_ARGS = {
    "category_include": {"values"},
    "category_exclude": {"values"},
    "numeric_compare": {"operator", "value"},
    "date_filter": {
        "include_years",
        "exclude_years",
        "exclude_months",
        "exclude_ranges",
        "date_from",
        "date_to",
        "include_undefined",
        "undefined_values",
        "include_blanks",
    },
}
AGGREGATES = {"sum", "avg", "min", "max", "count", "count_nonblank"}


def _names(value: Any, allowed: set[str], *, empty: bool = False) -> bool:
    return (
        isinstance(value, list)
        and (bool(value) or empty)
        and all(isinstance(name, str) and name in allowed for name in value)
        and len(set(value)) == len(value)
    )


def _number(value: Any) -> bool:
    return type(value) in (float, int) and math.isfinite(value)


def _strings(params: dict[str, Any], key: str, *, empty: bool = False) -> bool:
    value = params.get(key, [])
    return (
        isinstance(value, list)
        and (bool(value) or empty)
        and all(isinstance(item, str) and bool(item.strip()) for item in value)
    )


def _filter_valid(rule: Any, columns: set[str]) -> bool:
    if not isinstance(rule, dict) or not _names([rule.get("column")], columns):
        return False
    kind = rule.get("kind")
    if kind not in _FILTER_ARGS or set(rule) - {"kind", "column"} - _FILTER_ARGS[kind]:
        return False
    if kind in ("category_include", "category_exclude"):
        return _strings(rule, "values")
    if kind == "numeric_compare":
        return rule.get("operator") in (">", ">=", "<", "<=", "==", "!=") and _number(
            rule.get("value")
        )
    if kind != "date_filter":
        return False
    for field in ("include_years", "exclude_years"):
        years = rule.get(field, [])
        if not isinstance(years, list) or not all(type(y) is int and 1 <= y <= 9999 for y in years):
            return False
    for field in ("date_from", "date_to"):
        if rule.get(field) is not None and parse_date_value(rule[field]) is None:
            return False
    months = rule.get("exclude_months", [])
    ranges = rule.get("exclude_ranges", [])
    return (
        _strings(rule, "undefined_values", empty=True)
        and isinstance(months, list)
        and all(isinstance(m, str) and re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", m) for m in months)
        and isinstance(ranges, list)
        and all(
            isinstance(r, (list, tuple))
            and len(r) == 2
            and all(parse_date_value(date) is not None for date in r)
            for r in ranges
        )
        and all(
            isinstance(rule.get(key, False), bool)
            for key in ("include_undefined", "include_blanks")
        )
    )


def _sheet_valid(name: Any) -> bool:
    return (
        isinstance(name, str)
        and bool(name.strip())
        and len(name) <= 31
        and not (
            INVALID_SHEET.search(name)
            or name.startswith("'")
            or name.endswith("'")
            or name.casefold() == "history"
        )
    )


def check_operation_chain(plan: ExecutionPlan, profiles: list[WorkbookProfile]) -> list[str]:
    errors: list[str] = []
    filename = plan.output_filename
    if not isinstance(filename, str) or not re.fullmatch(
        r'[^<>:"/\\|?*\x00-\x1f]+\.xlsx', filename, re.I
    ):
        errors.append("Il nome di output deve essere un nome di file .xlsx locale.")
    if plan.mode not in ("new_workbook", "transform_existing"):
        errors.append("Modalità di esecuzione non supportata.")
    if not plan.operations:
        errors.append("Il piano non contiene operazioni.")
    if len(profiles) > 1 and not any(op.op is Op.MERGE_WORKBOOKS for op in plan.operations):
        errors.append("Il piano deve indicare come combinare tutti i workbook selezionati.")
    source_cols = [
        list(profile.primary_sheet.column_names) if profile.primary_sheet else []
        for profile in profiles
    ]
    datasets = {"main": source_cols[0] if source_cols else []}
    output_sheets: dict[str, set[str]] = {}
    reserved = (
        {s.name.casefold() for s in profiles[0].sheets}
        if profiles and plan.mode == "transform_existing"
        else set()
    )
    for spec in plan.operations:
        try:
            _check_operation(spec, datasets, source_cols, output_sheets, reserved)
        except (ValueError, KeyError, TypeError, OverflowError) as exc:
            errors.append(f"{spec.op.value}: {exc}")
    return errors


def _check_operation(
    spec: OperationSpec,
    datasets: dict[str, list[str]],
    sources: list[list[str]],
    output_sheets: dict[str, set[str]],
    reserved: set[str],
) -> None:
    params = spec.params
    op = spec.op
    unknown = set(params).difference(_ALLOWED_ARGS[op])
    if unknown:
        raise ValueError(f"Parametri non supportati: {', '.join(sorted(unknown))}.")
    if spec.target_dataset not in datasets:
        raise ValueError(f"Dataset '{spec.target_dataset}' non disponibile.")
    if spec.output_dataset is not None and op is not Op.GROUP_AGGREGATE:
        raise ValueError("Solo un raggruppamento può produrre un nuovo dataset.")
    existing = datasets[spec.target_dataset]
    columns = set(existing)

    def check_columns(key: str, *, empty: bool = False) -> bool:
        return _names(params.get(key, []), columns, empty=empty)

    if op is Op.MERGE_WORKBOOKS:
        strategy = params.get("strategy", "append")
        key = params.get("key_column")
        if strategy not in ("append", "left_join", "inner_join", "reconcile") or len(sources) < 2:
            raise ValueError("Combina almeno due workbook con una strategia supportata.")
        if strategy == "append":
            result = list(
                dict.fromkeys([*(col for cols in sources for col in cols), "Origine_File"])
            )
        else:
            if (
                len(sources) != 2
                or not isinstance(key, str)
                or not all(key in cols for cols in sources)
            ):
                raise ValueError(
                    "Join e riconciliazione richiedono due workbook e una chiave comune."
                )
            left, right = sources
            if strategy == "reconcile":
                result = [key, "Stato_Riconciliazione"] + [
                    f"{col}_{suffix}"
                    for col in left
                    if col != key and col in right
                    for suffix in ("File1", "File2", "Delta")
                ]
            else:
                result = list(left) + [
                    col if col not in left else f"{col}_File2" for col in right if col != key
                ]
            if len(result) != len(set(result)):
                raise ValueError("Il join produce nomi di colonna in conflitto.")
        datasets[spec.target_dataset] = result
    elif op is Op.CALCULATE_COLUMN:
        target = params.get("target_column")
        if not isinstance(target, str) or not target.strip():
            raise ValueError("Indica il nome della colonna calcolata.")
        kind = params.get("formula_type", "expression")
        if kind == "expression":
            from excelguard.copilot.parser import _check_safe_expression

            safe, message = _check_safe_expression(str(params.get("expression") or ""), columns)
            if not safe:
                raise ValueError(message)
            if target in columns:
                raise ValueError(
                    "Usa un nuovo nome per evitare riferimenti circolari nella formula."
                )
        elif kind == "category_multiplier_map":
            mapping = params.get("mapping")
            if not (
                _names([params.get("category_column")], columns)
                and isinstance(mapping, dict)
                and mapping
                and all(isinstance(k, str) and _number(v) for k, v in mapping.items())
                and _number(params.get("default_multiplier", 1.0))
            ):
                raise ValueError("Mappa di moltiplicatori per categoria non valida.")
        else:
            raise ValueError("Tipo di formula non consentito.")
        datasets[spec.target_dataset] = list(dict.fromkeys([*existing, target]))
    elif op is Op.FILTER_ROWS:
        rules = params.get("rules")
        if (
            not isinstance(rules, list)
            or not rules
            or not all(_filter_valid(rule, columns) for rule in rules)
        ):
            raise ValueError("Indica regole di filtro supportate e colonne esistenti.")
    elif op is Op.SELECT_COLUMNS:
        if not check_columns("columns"):
            raise ValueError("Indica colonne esistenti e senza duplicati.")
        datasets[spec.target_dataset] = params["columns"]
    elif op is Op.CLEAN_DATA:
        if params.get("normalize_case") not in (None, "upper", "lower") or any(
            key in params and not isinstance(params[key], bool)
            for key in ("trim_whitespace", "drop_empty_rows")
        ):
            raise ValueError("Opzioni di pulizia non supportate.")
    elif op is Op.DEDUPLICATE:
        if not check_columns("columns", empty=True) or params.get("keep", "first") not in (
            "first",
            "last",
        ):
            raise ValueError("Per i duplicati indica colonne esistenti e first oppure last.")
    elif op is Op.SORT_ROWS:
        by = params.get("by")
        if (
            not isinstance(by, list)
            or not by
            or not all(
                isinstance(item, dict)
                and set(item) <= {"column", "descending"}
                and _names([item.get("column")], columns)
                and isinstance(item.get("descending", False), bool)
                for item in by
            )
        ):
            raise ValueError("Indica colonne di ordinamento esistenti e una direzione.")
    elif op is Op.GROUP_AGGREGATE:
        granularity = params.get("granularity", "column")
        aggs = params.get("aggregations", [])
        fill = params.get("fill_years", [])
        if not (
            check_columns("group_by")
            and granularity in ("column", "month", "year")
            and (granularity == "column" or len(params["group_by"]) == 1)
            and isinstance(fill, list)
            and len(fill) <= 20
            and all(type(y) is int and 1 <= y <= 9999 for y in fill)
            and (not fill or granularity == "month")
            and _strings(params, "undefined_values", empty=True)
            and isinstance(params.get("blank_empty_average", False), bool)
            and isinstance(aggs, list)
            and all(
                isinstance(item, dict)
                and set(item) <= {"column", "func", "alias"}
                and item.get("func") in AGGREGATES
                and _names([item.get("column")], columns)
                and isinstance(item.get("alias"), str)
                and item["alias"].strip()
                for item in aggs
            )
        ):
            raise ValueError("Indica colonne, periodi e aggregazioni supportate.")
        result = [str(params.get("group_column_label") or "Gruppo")]
        if params.get("include_count", True):
            result.append(str(params.get("count_label") or "Conteggio"))
        result += [item["alias"] for item in aggs]
        out = spec.output_dataset or "summary"
        if out in datasets or not re.fullmatch(r"\w{1,40}", out) or len(result) != len(set(result)):
            raise ValueError("Dataset o colonne riepilogative in conflitto.")
        datasets[out] = result
    elif op is Op.CREATE_SHEET:
        name = params.get("sheet_name")
        dataset = params.get("dataset", spec.target_dataset)
        if not _sheet_valid(name) or name.casefold() in reserved or dataset not in datasets:
            raise ValueError("Nome foglio non valido o già usato, oppure dataset inesistente.")
        if any(
            key in params and not isinstance(params[key], bool)
            for key in ("formatted", "totals_row", "highlight_undefined", "values_only")
        ):
            raise ValueError("Le opzioni di formattazione e totali devono essere booleane.")
        if "total_label" in params and (
            not params.get("totals_row")
            or not isinstance(params["total_label"], str)
            or not params["total_label"].strip()
        ):
            raise ValueError("L'etichetta richiede una riga di totale.")
        if "total_multipliers" in params:
            multipliers = params["total_multipliers"]
            if not (
                params.get("totals_row")
                and isinstance(multipliers, dict)
                and _names(list(multipliers), set(datasets[dataset][1:]))
                and all(_number(factor) for factor in multipliers.values())
            ):
                raise ValueError("Il moltiplicatore del totale richiede una colonna e un numero.")
        reserved.add(name.casefold())
        output_sheets[name] = set(datasets[dataset])
    elif op is Op.ADD_CHART:
        if params.get("sheet_name") not in output_sheets or params.get("chart_type", "bar") not in (
            "bar",
            "pie",
            "line",
        ):
            raise ValueError("Il grafico deve usare un foglio creato e un tipo supportato.")
    elif op is Op.ADD_PIVOT:
        fields = output_sheets.get(params.get("source_sheet"), set())
        name = params.get("target_sheet")
        if (
            not _sheet_valid(name)
            or name.casefold() in reserved
            or not _names([params.get("row_field"), params.get("value_field")], fields)
        ):
            raise ValueError("Indica un nuovo foglio pivot e due colonne sorgente distinte.")
        reserved.add(name.casefold())
    else:
        raise ValueError("Operazione non consentita.")
