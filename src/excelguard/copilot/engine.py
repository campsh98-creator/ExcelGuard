"""Safe, deterministic, offline-first execution engine for ExcelGuard Copilot."""

from __future__ import annotations

import ast
import datetime as dt
import math
import operator
import re
import shutil
import tempfile
import time
import zipfile
from collections.abc import Callable
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from excelguard.com_driver import ComUnavailableError, ExcelSession, is_excel_com_available
from excelguard.copilot.models import (
    Ambiguity,
    AmbiguitySeverity,
    CopilotRunResult,
    ExecutionPlan,
    OperationSpec,
    OperationType,
)
from excelguard.copilot.parser import _check_safe_expression, validate_plan
from excelguard.copilot.profiler import (
    is_undefined_token,
    matches_undefined_date,
    normalize_text_key,
    parse_date_value,
    profile_workbook,
    read_sheet_table,
)
from excelguard.copilot.requirements import audit_original_instruction, uses_reviewed_report
from excelguard.copilot.validator import validate_copilot_output
from excelguard.models import ValidationCheck, ValidationResult, WorkbookStatus
from excelguard.ooxml_inspector import inspect_workbook_ooxml, sha256_file
from excelguard.pipeline import _atomic_publish, _unique_output_path

_BIN_OPS: dict[type[ast.operator], Any] = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
}

_UNARY_OPS: dict[type[ast.unaryop], Any] = {
    ast.UAdd: operator.pos,
    ast.USub: operator.neg,
}


@dataclass
class _Dataset:
    name: str
    columns: list[str]
    rows: list[dict[str, Any]]
    formula_cols: dict[str, dict[str, Any]] = field(default_factory=dict)


def _to_number(val: Any) -> float | None:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        cleaned = val.strip().replace(",", ".")
        if not cleaned or is_undefined_token(cleaned):
            return None
        try:
            return float(cleaned)
        except ValueError:
            return None
    return None


def _eval_safe_expr(expr: str, row: dict[str, Any], columns: list[str]) -> float | None:
    """Safely evaluate an arithmetic expression over a single row's numeric fields."""
    cleaned = expr.strip()
    if cleaned.startswith("="):
        cleaned = cleaned[1:].strip()

    env: dict[str, float] = {}
    masked = cleaned
    for idx, col in enumerate(sorted(columns, key=len, reverse=True)):
        placeholder = f"__col_{idx}__"
        pat = re.compile(rf"(?<![A-Za-z0-9_]){re.escape(col)}(?![A-Za-z0-9_])")
        if pat.search(masked):
            num = _to_number(row.get(col))
            if num is None:
                return None
            env[placeholder] = num
            masked = pat.sub(placeholder, masked)

    tree = ast.parse(masked, mode="eval")

    def _eval_node(node: ast.AST) -> float:
        if isinstance(node, ast.Expression):
            return _eval_node(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
            return float(node.value)
        if isinstance(node, ast.Name) and node.id in env:
            return env[node.id]
        if isinstance(node, ast.UnaryOp) and type(node.op) in _UNARY_OPS:
            return float(_UNARY_OPS[type(node.op)](_eval_node(node.operand)))
        if isinstance(node, ast.BinOp) and type(node.op) in _BIN_OPS:
            left = _eval_node(node.left)
            right = _eval_node(node.right)
            if isinstance(node.op, ast.Div) and abs(right) < 1e-12:
                raise ZeroDivisionError("Divisione per zero")
            return float(_BIN_OPS[type(node.op)](left, right))
        raise ValueError(f"Nodo espressione non consentito: {type(node).__name__}")

    try:
        res = _eval_node(tree)
        return res if math.isfinite(res) else None
    except ZeroDivisionError:
        return None


def _expr_to_excel_formula(expr: str, columns: list[str], excel_row_idx: int) -> str | None:
    """Translate a safe column arithmetic expression into an Excel row formula."""
    cleaned = expr.strip()
    if cleaned.startswith("="):
        cleaned = cleaned[1:].strip()

    col_letters = {col: get_column_letter(i + 1) for i, col in enumerate(columns)}
    out = cleaned
    for col in sorted(columns, key=len, reverse=True):
        pat = re.compile(rf"(?<![A-Za-z0-9_]){re.escape(col)}(?![A-Za-z0-9_])")
        if pat.search(out):
            out = pat.sub(f"{col_letters[col]}{excel_row_idx}", out)
    return f"={out}"


def _op_merge_workbooks(
    datasets: dict[str, _Dataset],
    source_paths: tuple[Path, ...],
    tables: tuple[tuple[str, int, str], ...],
    op: OperationSpec,
) -> None:
    strategy = str(op.params.get("strategy") or "append")
    key_col = op.params.get("key_column")
    loaded: list[tuple[str, list[str], list[dict[str, Any]]]] = []
    for p, (sheet, header, _) in zip(source_paths, tables, strict=True):
        _, _, hdrs, rows = read_sheet_table(p, sheet, header)
        loaded.append((p.name, list(hdrs), rows))

    if not loaded:
        return

    if strategy == "append":
        cols: list[str] = []
        for _, hdrs, _ in loaded:
            for h in hdrs:
                if h not in cols:
                    cols.append(h)
        if "Origine_File" not in cols:
            cols.append("Origine_File")
        out_rows: list[dict[str, Any]] = []
        for fname, _, rows in loaded:
            for r in rows:
                new_r = {c: r.get(c) for c in cols if c != "Origine_File"}
                new_r["Origine_File"] = fname
                out_rows.append(new_r)
        datasets[op.target_dataset] = _Dataset(name=op.target_dataset, columns=cols, rows=out_rows)
        return

    if len(loaded) < 2 or not key_col:
        raise ValueError("Join/riconciliazione richiede almeno 2 workbook e una colonna chiave.")

    _, cols1, rows1 = loaded[0]
    _, cols2, rows2 = loaded[1]

    def index_unique_keys(rows: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
        index = {}
        for row in rows:
            value = row.get(key_col)
            key = str(value).strip() if value is not None else ""
            if not key or key in index:
                raise ValueError(f"Chiave di join '{key_col}' vuota o duplicata: {key!r}.")
            index[key] = row
        return index

    map1 = index_unique_keys(rows1)
    map2 = index_unique_keys(rows2)

    if strategy in ("inner_join", "left_join"):
        merged_cols = list(cols1)
        extra_cols = [c for c in cols2 if c != key_col]
        for c in extra_cols:
            merged_cols.append(c if c not in merged_cols else f"{c}_File2")
        out_rows = []
        for r1 in rows1:
            k = str(r1.get(key_col, "")).strip()
            r2 = map2.get(k)
            if strategy == "inner_join" and r2 is None:
                continue
            combined = dict(r1)
            for c in extra_cols:
                out_c = c if c not in cols1 else f"{c}_File2"
                combined[out_c] = r2.get(c) if r2 is not None else None
            out_rows.append(combined)
        datasets[op.target_dataset] = _Dataset(
            name=op.target_dataset, columns=merged_cols, rows=out_rows
        )
        return

    if strategy == "reconcile":
        shared_cols = [c for c in cols1 if c in cols2 and c != key_col]
        rec_cols = [key_col, "Stato_Riconciliazione"]
        for c in shared_cols:
            rec_cols.extend([f"{c}_File1", f"{c}_File2", f"{c}_Delta"])
        all_keys = list(dict.fromkeys([*map1.keys(), *map2.keys()]))
        out_rows = []
        for k in all_keys:
            r1 = map1.get(k)
            r2 = map2.get(k)
            row_out: dict[str, Any] = {key_col: k}
            if r1 is None:
                row_out["Stato_Riconciliazione"] = "SOLO_FILE_2"
            elif r2 is None:
                row_out["Stato_Riconciliazione"] = "SOLO_FILE_1"
            else:
                has_diff = False
                for c in shared_cols:
                    v1 = r1.get(c)
                    v2 = r2.get(c)
                    n1 = _to_number(v1)
                    n2 = _to_number(v2)
                    if n1 is not None and n2 is not None:
                        delta = round(n1 - n2, 6)
                        if abs(delta) > 1e-6:
                            has_diff = True
                        row_out[f"{c}_Delta"] = delta
                    else:
                        same = ("" if v1 is None else str(v1).strip()) == (
                            "" if v2 is None else str(v2).strip()
                        )
                        if not same:
                            has_diff = True
                        row_out[f"{c}_Delta"] = "OK" if same else "DIFF"
                row_out["Stato_Riconciliazione"] = "DIFF" if has_diff else "MATCH"

            for c in shared_cols:
                row_out[f"{c}_File1"] = r1.get(c) if r1 else None
                row_out[f"{c}_File2"] = r2.get(c) if r2 else None
                row_out.setdefault(f"{c}_Delta", None)
            out_rows.append(row_out)
        datasets[op.target_dataset] = _Dataset(
            name=op.target_dataset, columns=rec_cols, rows=out_rows
        )


def _op_clean_data(ds: _Dataset, op: OperationSpec) -> None:
    trim = bool(op.params.get("trim_whitespace", True))
    drop_empty = bool(op.params.get("drop_empty_rows", True))
    case_mode = op.params.get("normalize_case")
    cleaned: list[dict[str, Any]] = []
    for row in ds.rows:
        new_row: dict[str, Any] = {}
        for col in ds.columns:
            val = row.get(col)
            if isinstance(val, str):
                if trim:
                    val = " ".join(val.split())
                if case_mode == "upper":
                    val = val.upper()
                elif case_mode == "lower":
                    val = val.lower()
                elif case_mode == "title":
                    val = val.title()
                if val == "":
                    val = None
            new_row[col] = val
        if drop_empty and all(v is None for v in new_row.values()):
            continue
        cleaned.append(new_row)
    ds.rows = cleaned


def _op_deduplicate(ds: _Dataset, op: OperationSpec) -> None:
    subset = [c for c in (op.params.get("columns") or ()) if c in ds.columns] or ds.columns
    keep = str(op.params.get("keep") or "first")
    if keep == "last":
        seen: set[tuple[Any, ...]] = set()
        kept_rev: list[dict[str, Any]] = []
        for row in reversed(ds.rows):
            key = tuple(str(row.get(c)).strip() if row.get(c) is not None else None for c in subset)
            if key not in seen:
                seen.add(key)
                kept_rev.append(row)
        ds.rows = list(reversed(kept_rev))
        return

    seen = set()
    kept: list[dict[str, Any]] = []
    for row in ds.rows:
        key = tuple(str(row.get(c)).strip() if row.get(c) is not None else None for c in subset)
        if key not in seen:
            seen.add(key)
            kept.append(row)
    ds.rows = kept


def _op_select_columns(ds: _Dataset, op: OperationSpec) -> None:
    cols = [c for c in (op.params.get("columns") or ()) if c in ds.columns]
    if not cols:
        return
    ds.columns = cols
    ds.rows = [{c: r.get(c) for c in cols} for r in ds.rows]


def _row_matches_filter_rule(row: dict[str, Any], rule: dict[str, Any]) -> bool:
    kind = rule.get("kind")
    col = str(rule.get("column") or "")
    val = row.get(col)

    if kind == "category_include":
        allowed = {normalize_text_key(v) for v in (rule.get("values") or ())}
        return normalize_text_key(str(val or "")) in allowed

    if kind == "category_exclude":
        blocked = {normalize_text_key(v) for v in (rule.get("values") or ())}
        return normalize_text_key(str(val or "")) not in blocked

    if kind == "numeric_compare":
        num = _to_number(val)
        if num is None:
            return False
        target = float(rule["value"])
        cmp_op = rule["operator"]
        if cmp_op == ">":
            return num > target
        if cmp_op == ">=":
            return num >= target
        if cmp_op == "<":
            return num < target
        if cmp_op == "<=":
            return num <= target
        if cmp_op == "!=":
            return num != target
        return num == target

    if kind == "date_filter":
        include_undef = bool(rule.get("include_undefined", False))
        d = parse_date_value(val)
        if d is None:
            return include_undef and matches_undefined_date(val, rule)

        inc_years = set(int(y) for y in (rule.get("include_years") or ()))
        exc_years = set(int(y) for y in (rule.get("exclude_years") or ()))
        exc_months = set(str(m) for m in (rule.get("exclude_months") or ()))
        exc_ranges = rule.get("exclude_ranges") or ()
        d_from = parse_date_value(rule.get("date_from")) if rule.get("date_from") else None
        d_to = parse_date_value(rule.get("date_to")) if rule.get("date_to") else None

        if inc_years and d.year not in inc_years:
            return False
        if d.year in exc_years:
            return False
        if f"{d.year:04d}-{d.month:02d}" in exc_months:
            return False
        for r_start, r_end in exc_ranges:
            ds_r = parse_date_value(r_start)
            de_r = parse_date_value(r_end)
            if ds_r and de_r and ds_r <= d <= de_r:
                return False
        if d_from and d < d_from:
            return False
        if d_to and d > d_to:
            return False
        return True

    raise ValueError(f"Tipo di filtro non supportato: {kind!r}.")


def _op_filter_rows(ds: _Dataset, op: OperationSpec) -> None:
    rules = list(op.params.get("rules") or ())
    if not rules:
        raise ValueError("Nessuna regola nel filtro.")
    ds.rows = [r for r in ds.rows if all(_row_matches_filter_rule(r, rule) for rule in rules)]


def _op_calculate_column(ds: _Dataset, op: OperationSpec) -> None:
    target = str(op.params["target_column"])
    ftype = str(op.params.get("formula_type") or "expression")

    if target not in ds.columns:
        ds.columns.append(target)

    if ftype == "category_multiplier_map":
        cat_col = str(op.params["category_column"])
        raw_map = op.params.get("mapping") or {}
        norm_map = {normalize_text_key(k): float(v) for k, v in raw_map.items()}
        default_val = float(op.params.get("default_multiplier", 1.0))
        for r in ds.rows:
            cat_key = normalize_text_key(str(r.get(cat_col) or ""))
            r[target] = norm_map.get(cat_key, default_val)
        return

    expr = str(op.params.get("expression") or "")
    for index, row in enumerate(ds.rows, start=1):
        value = _eval_safe_expr(expr, row, ds.columns)
        if value is None:
            raise ValueError(f"Calcolo {target!r} non definito alla riga dati {index}.")
        row[target] = value
    ds.formula_cols[target] = {"expression": expr}


def _op_sort_rows(ds: _Dataset, op: OperationSpec) -> None:
    specs = list(op.params.get("by") or ())
    for spec in reversed(specs):
        col = str(spec["column"])
        desc = bool(spec.get("descending", False))

        def _sort_key(row: dict[str, Any], c: str = col) -> tuple[int, Any]:
            v = row.get(c)
            if is_undefined_token(v):
                return (1, "")
            d = parse_date_value(v)
            if d is not None:
                return (0, d.isoformat())
            n = _to_number(v)
            if n is not None:
                return (1, n)
            return (2, str(v).lower())

        # Keep undefined rows last regardless of direction
        defined = [r for r in ds.rows if not is_undefined_token(r.get(col))]
        undef = [r for r in ds.rows if is_undefined_token(r.get(col))]
        defined.sort(key=_sort_key, reverse=desc)
        ds.rows = [*defined, *undef]


def _op_group_aggregate(datasets: dict[str, _Dataset], ds: _Dataset, op: OperationSpec) -> None:
    granularity = str(op.params.get("granularity") or "column")
    group_by = list(op.params.get("group_by") or ())
    group_label = str(op.params.get("group_column_label") or "Gruppo")
    count_label = str(op.params.get("count_label") or "Conteggio")
    include_count = bool(op.params.get("include_count", True))
    undef_label = op.params.get("undefined_group_label")
    aggregations = list(op.params.get("aggregations") or ())

    buckets: dict[str, list[dict[str, Any]]] = {
        f"{year:04d}-{month:02d}": []
        for year in op.params.get("fill_years", [])
        for month in range(1, 13)
    }
    for row in ds.rows:
        if granularity in ("month", "year") and group_by:
            raw_date = row.get(group_by[0])
            d = parse_date_value(raw_date)
            if d is None:
                if undef_label is None or not matches_undefined_date(raw_date, op.params):
                    continue
                key = str(undef_label)
            elif granularity == "month":
                key = f"{d.year:04d}-{d.month:02d}"
            else:
                key = f"{d.year:04d}"
        else:
            vals = [str(row[c]).strip() if row.get(c) is not None else "" for c in group_by]
            key = " | ".join(v if v else str(undef_label or "(Vuoto)") for v in vals)
        buckets.setdefault(key, []).append(row)

    # Sort period keys chronologically, placing undefined_group_label last
    keys = list(buckets.keys())
    if granularity in ("month", "year"):
        defined_keys = sorted(k for k in keys if k != undef_label)
        ordered_keys = [*defined_keys, *([str(undef_label)] if undef_label in buckets else [])]
    else:
        ordered_keys = sorted(keys)

    out_cols: list[str] = [group_label]
    if include_count:
        out_cols.append(count_label)
    for agg in aggregations:
        alias = str(agg.get("alias") or f"{agg.get('func', 'sum')}_{agg.get('column', '')}")
        if alias not in out_cols:
            out_cols.append(alias)

    out_rows: list[dict[str, Any]] = []
    for k in ordered_keys:
        grp_rows = buckets[k]
        entry: dict[str, Any] = {group_label: k}
        if include_count:
            entry[count_label] = len(grp_rows)
        for agg in aggregations:
            col = str(agg.get("column") or "")
            func = str(agg.get("func") or "sum").lower()
            alias = str(agg.get("alias") or f"{func}_{col}")
            nums = [n for n in (_to_number(r.get(col)) for r in grp_rows) if n is not None]
            if func == "sum":
                val = math.fsum(nums)
            elif func == "avg":
                empty_average = None if op.params.get("blank_empty_average") else 0.0
                val = (math.fsum(nums) / len(nums)) if nums else empty_average
            elif func == "min":
                val = min(nums) if nums else None
            elif func == "max":
                val = max(nums) if nums else None
            elif func == "count":
                val = len(nums)
            elif func == "count_nonblank":
                val = sum(r.get(col) is not None and r[col] != "" for r in grp_rows)
            else:
                raise ValueError(f"Aggregazione non supportata: {func!r}.")
            entry[alias] = val
        out_rows.append(entry)

    out_name = op.output_dataset or "summary"
    datasets[out_name] = _Dataset(name=out_name, columns=out_cols, rows=out_rows)


def _style_worksheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    ds: _Dataset,
    *,
    formatted: bool,
    totals_row: bool,
    highlight_undefined: bool,
    undef_label: str | None,
    values_only: bool = False,
    total_label: str | None = None,
    total_multipliers: dict[str, float] | None = None,
) -> None:
    if not ds.columns:
        return

    thin_side = Side(style="thin", color="CBD5E1")
    top_med = Side(style="medium", color="1E3A8A")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    totals_border = Border(left=thin_side, right=thin_side, top=top_med, bottom=thin_side)

    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    undef_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    totals_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    totals_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    body_font = Font(name="Calibri", size=10, color="0F172A")

    # Write header
    ws.append(list(ds.columns))
    for cell in ws[1]:
        cell.data_type = "s"
    if formatted:
        ws.row_dimensions[1].height = 24
        for c_idx in range(1, len(ds.columns) + 1):
            cell = ws.cell(row=1, column=c_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = cell_border

    formula_cols = {} if values_only else ds.formula_cols
    for col in set(ds.columns).intersection(formula_cols):
        safe, _ = _check_safe_expression(ds.formula_cols[col]["expression"], set(ds.columns))
        if not safe:
            raise ValueError("Il foglio di output deve includere le colonne usate dalle formule.")

    # Write body rows
    for r_offset, row_dict in enumerate(ds.rows, start=2):
        row_vals: list[Any] = []
        for col in ds.columns:
            if col in formula_cols:
                formula = _expr_to_excel_formula(
                    ds.formula_cols[col]["expression"], ds.columns, r_offset
                )
                row_vals.append(formula if formula else row_dict.get(col))
            else:
                v = row_dict.get(col)
                row_vals.append(v)
        ws.append(row_vals)
        for position, col in enumerate(ds.columns, start=1):
            cell = ws.cell(r_offset, position)
            if col not in formula_cols and isinstance(cell.value, str):
                cell.data_type = "s"

        if formatted:
            first_val = str(row_dict.get(ds.columns[0]) or "")
            is_undef_row = highlight_undefined and (
                (undef_label and first_val == undef_label)
                or first_val in ("Date non definite", "Undefined Dates")
            )
            for c_idx, col in enumerate(ds.columns, start=1):
                cell = ws.cell(row=r_offset, column=c_idx)
                cell.font = body_font
                cell.border = cell_border
                if is_undef_row:
                    cell.fill = undef_fill
                elif r_offset % 2 == 1:
                    cell.fill = zebra_fill

                raw_v = row_dict.get(col)
                if isinstance(raw_v, dt.date):
                    cell.number_format = "yyyy-mm-dd"
                elif isinstance(raw_v, int) and not isinstance(raw_v, bool):
                    cell.number_format = "#,##0"
                elif isinstance(raw_v, float):
                    cell.number_format = "#,##0.00" if abs(raw_v - round(raw_v)) > 1e-6 else "#,##0"

    # Optional Totals row with live Excel SUM formulas
    if totals_row and (ds.rows or total_label is not None):
        tot_r = len(ds.rows) + 2
        last_data_r = len(ds.rows) + 1
        tot_vals: list[Any] = [total_label or "Totale"]
        for c_idx, col in enumerate(ds.columns[1:], start=2):
            col_let = get_column_letter(c_idx)
            numeric = [r[col] for r in ds.rows if type(r.get(col)) in (int, float)]
            factor = total_multipliers.get(col) if total_multipliers is not None else 1
            should_sum = col in total_multipliers if total_multipliers is not None else (
                bool(numeric) and not col.casefold().startswith(("media_", "avg_"))
            )
            if not should_sum:
                tot_vals.append(None)
            elif values_only:
                tot_vals.append(math.fsum(numeric) * factor)
            else:
                formula = f"=SUM({col_let}2:{col_let}{last_data_r})" if ds.rows else "=0"
                if factor != 1:
                    formula += f"*({factor})"
                tot_vals.append(formula)
        ws.append(tot_vals)
        ws.cell(tot_r, 1).data_type = "s"
        if formatted:
            for c_idx, col in enumerate(ds.columns, start=1):
                cell = ws.cell(row=tot_r, column=c_idx)
                cell.fill = totals_fill
                cell.font = totals_font
                cell.border = totals_border
                if c_idx > 1 and cell.value is not None:
                    has_dec = any(
                        isinstance(r.get(col), float) and abs(r.get(col) - round(r.get(col))) > 1e-6
                        for r in ds.rows
                    )
                    factor = (total_multipliers or {}).get(col, 1)
                    has_dec |= factor != round(factor)
                    cell.number_format = "#,##0.00" if has_dec else "#,##0"

    if formatted:
        ws.freeze_panes = "A2"
        last_col = get_column_letter(len(ds.columns))
        last_row = max(1, len(ds.rows) + 1)
        ws.auto_filter.ref = f"A1:{last_col}{last_row}"
        for c_idx, col in enumerate(ds.columns, start=1):
            max_len = len(str(col))
            for r in ds.rows[:200]:
                max_len = max(max_len, len(str(r.get(col) or "")))
            ws.column_dimensions[get_column_letter(c_idx)].width = max(12, min(42, max_len + 4))


def _add_chart_to_sheet(
    wb: openpyxl.Workbook,
    sheet_name: str,
    chart_type: str,
    title: str,
    ds: _Dataset,
) -> None:
    if sheet_name not in wb.sheetnames or not ds.rows or len(ds.columns) < 2:
        return
    ws = wb[sheet_name]
    max_row = len(ds.rows) + 1
    max_col = len(ds.columns)

    if chart_type == "line":
        chart = LineChart()
    elif chart_type == "pie":
        chart = PieChart()
    else:
        chart = BarChart()

    chart.title = title
    chart.style = 10
    data_ref = Reference(ws, min_col=2, min_row=1, max_col=max_col, max_row=max_row)
    cats_ref = Reference(ws, min_col=1, min_row=2, max_row=max_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 16
    chart.height = 10
    anchor_col = get_column_letter(len(ds.columns) + 2)
    ws.add_chart(chart, f"{anchor_col}2")


def _create_pivots_via_com(
    work_path: Path, pivot_ops: list[OperationSpec], source_ranges: dict[str, str]
) -> tuple[bool, list[str]]:
    """Create native PivotTables and recalculate all formulas via Microsoft Excel COM."""
    warnings: list[str] = []
    try:
        with ExcelSession() as session:
            excel = session.app
            wb = excel.Workbooks.Open(
                str(work_path.resolve()),
                UpdateLinks=0,
                ReadOnly=False,
                IgnoreReadOnlyRecommended=True,
            )
            try:
                for p_op in pivot_ops:
                    src_sheet = str(p_op.params.get("source_sheet") or "")
                    tgt_sheet = str(p_op.params.get("target_sheet") or "Pivot_Copilot")
                    pivot_name = str(p_op.params.get("pivot_name") or "CopilotPivot")
                    row_field = str(p_op.params.get("row_field") or "")
                    val_field = str(p_op.params.get("value_field") or "")

                    src_addr = (
                        f"'{src_sheet.replace(chr(39), chr(39) * 2)}'!{source_ranges[src_sheet]}"
                    )

                    existing_names = {str(s.Name) for s in wb.Worksheets}
                    if tgt_sheet in existing_names:
                        ws_tgt = wb.Worksheets(tgt_sheet)
                    else:
                        ws_tgt = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
                        ws_tgt.Name = tgt_sheet

                    pc = wb.PivotCaches().Create(SourceType=1, SourceData=src_addr)
                    pt = pc.CreatePivotTable(
                        TableDestination=ws_tgt.Range("A3"),
                        TableName=pivot_name,
                    )
                    if row_field:
                        pt.PivotFields(row_field).Orientation = 1  # xlRowField
                    if val_field:
                        pt.AddDataField(
                            pt.PivotFields(val_field),
                            f"Sum of {val_field}",
                            -4157,  # xlSum
                        )
                    pt.RefreshTable()
                    pt = pc = ws_tgt = None

                try:
                    excel.CalculateFullRebuild()
                except Exception:
                    excel.CalculateFull()
                wb.Save()
            finally:
                try:
                    wb.Close(SaveChanges=False)
                except Exception:
                    pass
                wb = excel = None
        return True, warnings
    except ComUnavailableError as exc:
        warnings.append(f"Excel COM non disponibile ({exc}): ricalcolo cache/Pivot rimandato.")
        return False, warnings
    except Exception as exc:
        warnings.append(f"Errore Excel COM durante ricalcolo/Pivot: {exc}")
        return False, warnings


def execute_copilot_plan(
    plan: ExecutionPlan,
    output_dir: Path,
    *,
    use_com: bool = True,
    overwrite: bool = False,
    can_publish: Callable[[], bool] | None = None,
    publish_unverified: bool = True,
) -> CopilotRunResult:
    """Execute a validated ExecutionPlan on isolated copies, validate, and publish atomically."""
    t0 = time.perf_counter()
    source_sha256s = {str(p): sha256_file(p) for p in plan.source_workbooks if p.exists()}
    binding_ok = bool(plan.source_tables) and len(plan.source_tables) == len(plan.source_workbooks)
    if binding_ok:
        binding_ok = all(
            source_sha256s.get(str(path)) == digest
            for path, (_, _, digest) in zip(plan.source_workbooks, plan.source_tables, strict=True)
        )

    if not plan.has_blocking_ambiguities:
        try:
            if len(plan.source_tables) != len(plan.source_workbooks) or not plan.source_tables:
                raise ValueError(
                    "Piano senza binding ai fogli sorgente. Genera una nuova anteprima."
                )
            if not binding_ok:
                raise ValueError("Un workbook sorgente è cambiato. Genera una nuova anteprima.")
            profiles = [
                replace(profile_workbook(path), selected_sheet=sheet)
                for path, (sheet, _, _) in zip(
                    plan.source_workbooks, plan.source_tables, strict=True
                )
            ]
            checked = validate_plan(plan, profiles)
            if checked.source_tables != plan.source_tables:
                raise ValueError("Il foglio o la riga di intestazione è cambiato.")
            plan = checked
            coverage_errors = (
                [] if plan.has_blocking_ambiguities else audit_original_instruction(plan, profiles)
            )
        except (ValueError, KeyError, TypeError, OSError) as exc:
            coverage_errors = [str(exc)]
        plan = replace(
            plan,
            ambiguities=(
                *plan.ambiguities,
                *(
                    Ambiguity("ORIGINAL_INSTRUCTION", AmbiguitySeverity.BLOCKING, message)
                    for message in coverage_errors
                ),
            ),
        )

    if plan.has_blocking_ambiguities:
        msg = "; ".join(
            (
                *(a.message for a in plan.ambiguities if a.severity == AmbiguitySeverity.BLOCKING),
                *plan.unsupported_requests,
            )
        )
        val = ValidationResult(
            status=WorkbookStatus.REVISIONE_MANUALE,
            checks=(
                ValidationCheck(
                    name="plan_ambiguity_gate",
                    passed=False,
                    detail=msg,
                ),
            ),
            original_sha256_verified=binding_ok,
            output_sha256=None,
            summary=f"Esecuzione bloccata per ambiguità: {msg}",
        )
        return CopilotRunResult(
            plan=plan,
            output_path=None,
            source_sha256s=source_sha256s,
            output_sha256=None,
            sheets_created=(),
            filtered_row_count=0,
            summary_headers=(),
            summary_rows=(),
            validation=val,
            used_com=False,
            elapsed_seconds=time.perf_counter() - t0,
            warnings=plan.warnings,
            error_detail=msg,
        )

    if not plan.source_workbooks:
        raise ValueError("Nessun workbook sorgente nel piano.")

    output_dir.mkdir(parents=True, exist_ok=True)
    tmp_dir = Path(tempfile.mkdtemp(prefix=".eg_cop_", dir=output_dir))
    warnings = list(plan.warnings)
    used_com_flag = False
    try:
        # Load the exact table that the planner profiled.
        sheet_name, header_row, _ = plan.source_tables[0]
        _, _, hdrs, rows = read_sheet_table(plan.source_workbooks[0], sheet_name, header_row)
        datasets: dict[str, _Dataset] = {
            "main": _Dataset(name="main", columns=list(hdrs), rows=rows)
        }

        sheet_ops: list[OperationSpec] = []
        chart_ops: list[OperationSpec] = []
        pivot_ops: list[OperationSpec] = []
        undef_label_seen: str | None = None

        for op in plan.operations:
            ds = datasets[op.target_dataset]
            if op.op == OperationType.MERGE_WORKBOOKS:
                _op_merge_workbooks(datasets, plan.source_workbooks, plan.source_tables, op)
            elif op.op == OperationType.CLEAN_DATA:
                _op_clean_data(ds, op)
            elif op.op == OperationType.DEDUPLICATE:
                _op_deduplicate(ds, op)
            elif op.op == OperationType.SELECT_COLUMNS:
                _op_select_columns(ds, op)
            elif op.op == OperationType.FILTER_ROWS:
                _op_filter_rows(ds, op)
            elif op.op == OperationType.CALCULATE_COLUMN:
                _op_calculate_column(ds, op)
            elif op.op == OperationType.SORT_ROWS:
                _op_sort_rows(ds, op)
            elif op.op == OperationType.GROUP_AGGREGATE:
                if op.params.get("undefined_group_label"):
                    undef_label_seen = str(op.params["undefined_group_label"])
                _op_group_aggregate(datasets, ds, op)
            elif op.op == OperationType.CREATE_SHEET:
                sheet_ops.append(op)
            elif op.op == OperationType.ADD_CHART:
                chart_ops.append(op)
            elif op.op == OperationType.ADD_PIVOT:
                pivot_ops.append(op)

        # Ensure at least one sheet is emitted
        if not sheet_ops:
            sheet_ops.append(
                OperationSpec(
                    op=OperationType.CREATE_SHEET,
                    params={
                        "sheet_name": "Risultato_Copilot",
                        "dataset": "summary" if "summary" in datasets else "main",
                        "formatted": True,
                        "totals_row": "summary" in datasets,
                        "highlight_undefined": undef_label_seen is not None,
                    },
                    description="Crea foglio risultato",
                )
            )

        work_copy = tmp_dir / "copilot_work.xlsx"
        if plan.mode == "transform_existing":
            original = plan.source_workbooks[0]
            inspected = inspect_workbook_ooxml(original)
            with zipfile.ZipFile(original) as archive:
                has_queries = any(
                    part == "xl/connections.xml" or part.startswith("xl/queryTables/")
                    for part in archive.namelist()
                )
            risky_formula = any(
                snap.formula
                and re.search(
                    r"\b(?:WEBSERVICE|RTD|STOCKHISTORY|IMAGE|CALL|REGISTER)\s*\(|\|[^!]+!",
                    snap.formula,
                    re.I,
                )
                for cells in inspected.cells.values()
                for snap in cells.values()
            )
            if (
                original.suffix.lower() != ".xlsx"
                or inspected.external_links
                or has_queries
                or risky_formula
            ):
                raise ValueError(
                    "Trasformazione in copia disponibile per .xlsx senza query "
                    "o riferimenti esterni. "
                    "Scegli Nuovo Workbook per esportare i dati."
                )
            shutil.copy2(original, work_copy)
            wb = openpyxl.load_workbook(work_copy)
        else:
            wb = openpyxl.Workbook()
            default_ws = wb.active
            default_ws.title = "__temp_placeholder__"

        sheets_created: list[str] = []
        created_datasets_by_sheet: dict[str, _Dataset] = {}

        for s_op in sheet_ops:
            sname = str(s_op.params.get("sheet_name") or "Foglio_Copilot")[:31]
            ds_name = str(s_op.params.get("dataset") or s_op.target_dataset or "main")
            target_ds = datasets[ds_name]
            if sname in wb.sheetnames:
                raise ValueError(f"Il foglio {sname!r} esiste già nel workbook.")
            ws = wb.create_sheet(title=sname)
            _style_worksheet(
                ws,
                target_ds,
                formatted=bool(s_op.params.get("formatted", True)),
                totals_row=bool(s_op.params.get("totals_row", False)),
                highlight_undefined=bool(s_op.params.get("highlight_undefined", False)),
                undef_label=undef_label_seen,
                values_only=s_op.params.get("values_only", False),
                total_label=s_op.params.get("total_label"),
                total_multipliers=s_op.params.get("total_multipliers"),
            )
            sheets_created.append(sname)
            created_datasets_by_sheet[sname] = target_ds

        if "__temp_placeholder__" in wb.sheetnames and len(wb.sheetnames) > 1:
            del wb["__temp_placeholder__"]

        for c_op in chart_ops:
            sname = str(c_op.params.get("sheet_name") or sheets_created[-1])[:31]
            c_ds = created_datasets_by_sheet.get(sname)
            if c_ds is not None:
                _add_chart_to_sheet(
                    wb,
                    sname,
                    str(c_op.params.get("chart_type") or "bar"),
                    str(c_op.params.get("title") or "Grafico"),
                    c_ds,
                )

        wb.save(work_copy)
        wb.close()

        # Optional Excel COM pass for PivotTables and formula cache recalculation
        has_formulas = any(
            not op.params.get("values_only") and (
                op.params.get("totals_row")
                or created_datasets_by_sheet[op.params["sheet_name"]].formula_cols
            )
            for op in sheet_ops
        )
        source_ranges = {
            name: f"A1:{get_column_letter(len(ds.columns))}{len(ds.rows) + 1}"
            for name, ds in created_datasets_by_sheet.items()
        }
        if use_com and (pivot_ops or has_formulas) and is_excel_com_available():
            com_ok, com_warns = _create_pivots_via_com(work_copy, pivot_ops, source_ranges)
            used_com_flag = com_ok
            warnings.extend(com_warns)
            if com_ok and pivot_ops:
                for p_op in pivot_ops:
                    p_sheet = str(p_op.params.get("target_sheet") or "Pivot_Copilot")[:31]
                    if p_sheet not in sheets_created:
                        sheets_created.append(p_sheet)
        if pivot_ops and not used_com_flag:
            from excelguard.copilot.native_pivots import create_native_pivots

            try:
                sheets_created.extend(create_native_pivots(work_copy, pivot_ops, source_ranges))
            except (ImportError, ValueError, RuntimeError) as exc:
                warnings.append(f"PivotTable non creata: {exc}")

        summary_ds = datasets.get("summary") or datasets["main"]
        summary_headers = tuple(summary_ds.columns)
        summary_rows = tuple(tuple(r.get(c) for c in summary_ds.columns) for r in summary_ds.rows)
        filtered_count = len(datasets["main"].rows)

        # Pre-publish independent validation
        pre_val = validate_copilot_output(
            plan=plan,
            source_sha256s=source_sha256s,
            output_path=work_copy,
            expected_sheets=tuple(sheets_created),
            expected_tables={
                name: (ds.columns, ds.rows, set(ds.formula_cols))
                for name, ds in created_datasets_by_sheet.items()
            },
            used_com=used_com_flag,
        )
        if pre_val.status == WorkbookStatus.ERRORE:
            raise RuntimeError(pre_val.summary)

        if can_publish is not None and not can_publish():
            raise ValueError("Gli input sono cambiati durante l'esecuzione.")
        final_output = None
        allow_unverified = publish_unverified and not uses_reviewed_report(plan)
        if allow_unverified or pre_val.status == WorkbookStatus.VALIDATO:
            final_output = _unique_output_path(
                output_dir, plan.output_filename, overwrite=overwrite
            )
            if any(final_output.resolve() == source.resolve() for source in plan.source_workbooks):
                raise ValueError("Il percorso di output coincide con un workbook sorgente.")
            _atomic_publish(work_copy, final_output)

        return CopilotRunResult(
            plan=plan,
            output_path=final_output,
            source_sha256s=source_sha256s,
            output_sha256=pre_val.output_sha256 if final_output else None,
            sheets_created=tuple(sheets_created),
            filtered_row_count=filtered_count,
            summary_headers=summary_headers,
            summary_rows=summary_rows,
            validation=pre_val,
            used_com=used_com_flag,
            elapsed_seconds=time.perf_counter() - t0,
            warnings=tuple(dict.fromkeys(warnings)),
        )
    except Exception as exc:
        orig_ok = all(
            Path(p).is_file() and sha256_file(Path(p)) == sha for p, sha in source_sha256s.items()
        )
        err_val = ValidationResult(
            status=WorkbookStatus.ERRORE,
            checks=(
                ValidationCheck(
                    name="originals_immutability",
                    passed=orig_ok,
                    detail="Originali intatti." if orig_ok else "SHA-256 originale modificato!",
                ),
                ValidationCheck(
                    name="copilot_execution",
                    passed=False,
                    detail=str(exc),
                ),
            ),
            original_sha256_verified=orig_ok,
            output_sha256=None,
            summary=f"Errore esecuzione Copilot: {exc}",
        )
        return CopilotRunResult(
            plan=plan,
            output_path=None,
            source_sha256s=source_sha256s,
            output_sha256=None,
            sheets_created=(),
            filtered_row_count=0,
            summary_headers=(),
            summary_rows=(),
            validation=err_val,
            used_com=used_com_flag,
            elapsed_seconds=time.perf_counter() - t0,
            warnings=tuple(dict.fromkeys(warnings)),
            error_detail=str(exc),
        )
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
