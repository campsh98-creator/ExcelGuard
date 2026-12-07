"""Deterministic Excel workbook analyzer (read-only)."""

from __future__ import annotations

import datetime as dt
import re
import time
from collections import Counter
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple

from excelguard.models import (
    AnalysisResult,
    Finding,
    FindingKind,
    FixAction,
    RulesConfig,
    Severity,
    WorkbookInspection,
)
from excelguard.ooxml_inspector import EXCEL_ERROR_TOKENS, inspect_workbook_ooxml

CELL_REF_RE = re.compile(r"(?<![A-Za-z0-9_])(\$?[A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_])")
QUOTED_STR_RE = re.compile(r'"[^"]*"')
SHEET_REF_RE = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_.\-]+))![\$]?[A-Z]{1,3}[\$]?\d+")
EXT_LINK_FORMULA_RE = re.compile(r"\[[^\]]+\.(?:xlsx|xlsm|xlsb|xls)\]", re.IGNORECASE)
TOTAL_LABEL_RE = re.compile(
    r"\b(?:total|totale|somma|subtotale|subtotal|grand\s+total)\b", re.IGNORECASE
)
VERTICAL_AGG_RE = re.compile(
    r"^=\s*(?:SUM|AVERAGE|COUNT|COUNTA|MIN|MAX|SUBTOTAL)\s*\(\s*\$?([A-Z]{1,3})\$?\d+\s*:\s*\$?([A-Z]{1,3})\$?\d+\s*\)$",
    re.IGNORECASE,
)


def _strip_string_literals(formula: str) -> str:
    return QUOTED_STR_RE.sub('""', formula)


def canonicalize_row_formula(formula: str, row: int) -> str:
    """Replace unanchored row references matching `row` with `{row}` outside string literals."""
    if not formula.startswith("="):
        return formula

    out_parts: list[str] = []
    pos = 0
    for m in QUOTED_STR_RE.finditer(formula):
        segment = formula[pos : m.start()]
        out_parts.append(_canonicalize_segment(segment, row))
        out_parts.append(m.group(0))
        pos = m.end()
    out_parts.append(_canonicalize_segment(formula[pos:], row))
    return "".join(out_parts)


def _canonicalize_segment(segment: str, row: int) -> str:
    row_str = str(row)

    def _repl(match: re.Match[str]) -> str:
        col_part, dollar_row, num_part = match.group(1), match.group(2), match.group(3)
        if not dollar_row and num_part == row_str:
            return f"{col_part}{{row}}"
        return match.group(0)

    return CELL_REF_RE.sub(_repl, segment)


def instantiate_row_formula(template: str, row: int) -> str:
    """Instantiate a canonical `{row}` formula template for a concrete row."""
    return template.replace("{row}", str(row))


def referenced_same_row_columns(template: str, target_col: str) -> set[str]:
    """Return column letters referenced with `{row}` in a canonical template (excluding target)."""
    cols: set[str] = set()
    cleaned = _strip_string_literals(template)
    for m in re.finditer(r"\$?([A-Z]{1,3})\{row\}", cleaned):
        col = m.group(1).upper()
        if col != target_col.upper():
            cols.add(col)
    # Also expand ranges like B{row}:D{row}
    for m in re.finditer(r"\$?([A-Z]{1,3})\{row\}:\$?([A-Z]{1,3})\{row\}", cleaned):
        c1 = column_index_from_string(m.group(1).upper())
        c2 = column_index_from_string(m.group(2).upper())
        for idx in range(min(c1, c2), max(c1, c2) + 1):
            col = get_column_letter(idx)
            if col != target_col.upper():
                cols.add(col)
    return cols


def _is_empty(val: Any) -> bool:
    return val is None or (isinstance(val, str) and val.strip() == "")


def _is_error_val(val: Any) -> bool:
    return isinstance(val, str) and val.strip() in EXCEL_ERROR_TOKENS


def _is_summary_row(
    row: int,
    max_col: int,
    formulas_by_coord: dict[str, str],
    values_by_coord: dict[str, Any],
    target_col: str,
) -> bool:
    target_coord = f"{target_col}{row}"
    tf = formulas_by_coord.get(target_coord)
    if tf:
        m = VERTICAL_AGG_RE.match(tf.strip())
        if (
            m
            and m.group(1).upper() == target_col.upper()
            and m.group(2).upper() == target_col.upper()
        ):
            return True

    for col_idx in range(1, min(max_col, 25) + 1):
        coord = f"{get_column_letter(col_idx)}{row}"
        val = values_by_coord.get(coord)
        if isinstance(val, str) and TOTAL_LABEL_RE.search(val):
            return True
    return False


def _load_openpyxl_snapshots(
    path: Path,
) -> tuple[dict[str, dict[str, str]], dict[str, dict[str, Any]], dict[str, tuple[int, int]]]:
    """Read formulas (data_only=False) and cached values (data_only=True) without modifying file."""
    formulas: dict[str, dict[str, str]] = {}
    values: dict[str, dict[str, Any]] = {}
    bounds: dict[str, tuple[int, int]] = {}

    wb_f = openpyxl.load_workbook(path, data_only=False, read_only=True)
    try:
        for sheet_name in wb_f.sheetnames:
            ws = wb_f[sheet_name]
            s_formulas: dict[str, str] = {}
            max_r = 0
            max_c = 0
            for row_idx, row in enumerate(ws.iter_rows(values_only=False), start=1):
                for col_idx, cell in enumerate(row, start=1):
                    val = cell.value
                    if val is not None:
                        max_r = max(max_r, row_idx)
                        max_c = max(max_c, col_idx)
                    if isinstance(val, str) and val.startswith("="):
                        coord = f"{get_column_letter(col_idx)}{row_idx}"
                        s_formulas[coord] = val
            formulas[sheet_name] = s_formulas
            bounds[sheet_name] = (max_r, max_c)
    finally:
        wb_f.close()

    wb_v = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        for sheet_name in wb_v.sheetnames:
            ws = wb_v[sheet_name]
            s_vals: dict[str, Any] = {}
            for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                for col_idx, val in enumerate(row, start=1):
                    if val is not None:
                        coord = f"{get_column_letter(col_idx)}{row_idx}"
                        s_vals[coord] = val
            values[sheet_name] = s_vals
    finally:
        wb_v.close()

    return formulas, values, bounds


def _parse_range_ref(ref: str) -> tuple[int, int, int, int] | None:
    if ":" not in ref:
        return None
    start_str, end_str = ref.split(":", 1)
    start_clean = start_str.replace("$", "").strip()
    end_clean = end_str.replace("$", "").strip()
    try:
        r1, c1 = coordinate_to_tuple(start_clean)
        r2, c2 = coordinate_to_tuple(end_clean)
        return (min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2))
    except Exception:
        return None


def _detect_formula_and_reference_issues(
    inspection: WorkbookInspection,
    formulas_by_sheet: dict[str, dict[str, str]],
    values_by_sheet: dict[str, dict[str, Any]],
    bounds_by_sheet: dict[str, tuple[int, int]],
    rules: RulesConfig,
) -> list[Finding]:
    findings: list[Finding] = []
    sheet_set = set(inspection.sheets)

    # 1. Defined names broken references
    for name, expr in inspection.defined_names.items():
        if "#REF!" in expr:
            findings.append(
                Finding(
                    kind=FindingKind.BROKEN_REFERENCE,
                    severity=Severity.ERROR,
                    sheet="(Workbook)",
                    location=name,
                    message=f"Nome definito '{name}' contiene riferimento interrotto (#REF!).",
                    auto_fixable=False,
                    current_value=expr,
                )
            )
        if EXT_LINK_FORMULA_RE.search(expr):
            findings.append(
                Finding(
                    kind=FindingKind.EXTERNAL_LINK,
                    severity=Severity.WARNING,
                    sheet="(Workbook)",
                    location=name,
                    message=f"Nome definito '{name}' punta a un file esterno: {expr}",
                    auto_fixable=False,
                    current_value=expr,
                )
            )

    # 2. External link XML parts
    for ext_part in inspection.external_links:
        findings.append(
            Finding(
                kind=FindingKind.EXTERNAL_LINK,
                severity=Severity.WARNING,
                sheet="(Workbook)",
                location=ext_part,
                message=f"Collegamento a workbook esterno rilevato ({ext_part}).",
                auto_fixable=False,
            )
        )

    # Track coordinates that will be repaired by canonical column patterns
    auto_repair_coords: set[tuple[str, str]] = set()

    # 3. Canonical formula column pattern analysis (auto-detected + explicit rules)
    explicit_by_sheet_col: dict[tuple[str, str], tuple[int, int | None, str]] = {
        (r.sheet, r.column.upper()): (r.start_row, r.end_row, r.template)
        for r in rules.formula_columns
    }

    for sheet_name in inspection.sheets:
        s_formulas = formulas_by_sheet.get(sheet_name, {})
        s_values = values_by_sheet.get(sheet_name, {})
        ooxml_cells = inspection.cells.get(sheet_name, {})
        max_r, max_c = bounds_by_sheet.get(sheet_name, (0, 0))
        if max_r == 0 or max_c == 0:
            continue

        # Merge cached values from OOXML inspector if openpyxl data_only missed anything
        merged_values = dict(s_values)
        for coord, snap in ooxml_cells.items():
            if coord not in merged_values and snap.value is not None:
                merged_values[coord] = snap.value

        for col_idx in range(1, max_c + 1):
            col_letter = get_column_letter(col_idx)
            explicit_rule = explicit_by_sheet_col.get((sheet_name, col_letter))

            # Collect rows where this column or adjacent columns have content
            populated_rows = sorted(
                {
                    int(m.group(1))
                    for coord in set(merged_values.keys()) | set(s_formulas.keys())
                    if (m := re.match(r"^[A-Z]{1,3}(\d+)$", coord))
                }
            )
            if not populated_rows:
                continue

            if explicit_rule is not None:
                start_row, end_row_cfg, template = explicit_rule
                end_row = end_row_cfg or max(populated_rows)
                candidate_rows = [
                    r
                    for r in range(start_row, end_row + 1)
                    if not _is_summary_row(r, max_c, s_formulas, merged_values, col_letter)
                ]
                _evaluate_formula_column(
                    sheet_name=sheet_name,
                    col_letter=col_letter,
                    template=template,
                    candidate_rows=candidate_rows,
                    s_formulas=s_formulas,
                    merged_values=merged_values,
                    rules=rules,
                    findings=findings,
                    auto_repair_coords=auto_repair_coords,
                )
                continue

            # Auto-detect canonical formula pattern in column
            # Skip row 1 (header) by default; look at rows >= 2
            templates_by_row: dict[int, str] = {}
            non_empty_data_rows: list[int] = []
            for r in range(2, max_r + 1):
                if _is_summary_row(r, max_c, s_formulas, merged_values, col_letter):
                    continue
                coord = f"{col_letter}{r}"
                f_val = s_formulas.get(coord)
                v_val = merged_values.get(coord)
                if f_val and not _is_error_val(v_val) and "#REF!" not in f_val:
                    tmpl = canonicalize_row_formula(f_val, r)
                    # Only treat as row-relative pattern if {row} appears in formula
                    if "{row}" in tmpl:
                        templates_by_row[r] = tmpl
                if f_val or not _is_empty(v_val):
                    non_empty_data_rows.append(r)

            if len(templates_by_row) < 4 or not non_empty_data_rows:
                continue

            counts = Counter(templates_by_row.values())
            dominant_tmpl, dominant_count = counts.most_common(1)[0]
            coverage = dominant_count / len(non_empty_data_rows)
            if dominant_count < 4 or coverage < 0.80:
                continue

            matching_rows = [r for r, t in templates_by_row.items() if t == dominant_tmpl]
            min_match_row = min(matching_rows)
            max_match_row = max(matching_rows)

            # Expand slightly to contiguous table rows that have input values
            ref_cols = referenced_same_row_columns(dominant_tmpl, col_letter)
            data_block_rows: list[int] = []
            for r in range(min_match_row, max_r + 1):
                if _is_summary_row(r, max_c, s_formulas, merged_values, col_letter):
                    continue
                coord = f"{col_letter}{r}"
                has_cell = coord in s_formulas or not _is_empty(merged_values.get(coord))
                has_inputs = bool(ref_cols) and all(
                    not _is_empty(merged_values.get(f"{rc}{r}"))
                    and not _is_error_val(merged_values.get(f"{rc}{r}"))
                    for rc in ref_cols
                )
                if r <= max_match_row and (has_cell or has_inputs):
                    data_block_rows.append(r)
                elif r > max_match_row and has_inputs:
                    data_block_rows.append(r)
                elif r > max_match_row and not has_cell and not has_inputs:
                    break

            _evaluate_formula_column(
                sheet_name=sheet_name,
                col_letter=col_letter,
                template=dominant_tmpl,
                candidate_rows=data_block_rows,
                s_formulas=s_formulas,
                merged_values=merged_values,
                rules=rules,
                findings=findings,
                auto_repair_coords=auto_repair_coords,
            )

        # 4. General per-cell formula error & broken reference checks
        all_coords = sorted(set(s_formulas.keys()) | set(merged_values.keys()))
        for coord in all_coords:
            if (sheet_name, coord) in auto_repair_coords:
                continue
            f_val = s_formulas.get(coord)
            v_val = merged_values.get(coord)

            if f_val:
                cleaned_f = _strip_string_literals(f_val)
                if "#REF!" in cleaned_f:
                    findings.append(
                        Finding(
                            kind=FindingKind.BROKEN_REFERENCE,
                            severity=Severity.ERROR,
                            sheet=sheet_name,
                            location=coord,
                            message=f"Formula contiene #REF!: {f_val}",
                            auto_fixable=False,
                            current_value=f_val,
                        )
                    )
                if EXT_LINK_FORMULA_RE.search(cleaned_f):
                    findings.append(
                        Finding(
                            kind=FindingKind.EXTERNAL_LINK,
                            severity=Severity.WARNING,
                            sheet=sheet_name,
                            location=coord,
                            message=f"Formula contiene collegamento esterno: {f_val}",
                            auto_fixable=False,
                            current_value=f_val,
                        )
                    )
                for m in SHEET_REF_RE.finditer(cleaned_f):
                    ref_sheet = m.group(1) or m.group(2)
                    if ref_sheet and ref_sheet not in sheet_set:
                        findings.append(
                            Finding(
                                kind=FindingKind.BROKEN_REFERENCE,
                                severity=Severity.ERROR,
                                sheet=sheet_name,
                                location=coord,
                                message=(
                                    f"Riferimento a foglio inesistente '{ref_sheet}' in: {f_val}"
                                ),
                                auto_fixable=False,
                                current_value=f_val,
                            )
                        )

            if _is_error_val(v_val):
                findings.append(
                    Finding(
                        kind=FindingKind.FORMULA_ERROR,
                        severity=Severity.ERROR,
                        sheet=sheet_name,
                        location=coord,
                        message=f"Errore formula rilevato ({v_val}).",
                        auto_fixable=False,
                        current_value=f_val or str(v_val),
                    )
                )

    return findings


def _evaluate_formula_column(
    *,
    sheet_name: str,
    col_letter: str,
    template: str,
    candidate_rows: list[int],
    s_formulas: dict[str, str],
    merged_values: dict[str, Any],
    rules: RulesConfig,
    findings: list[Finding],
    auto_repair_coords: set[tuple[str, str]],
) -> None:
    ref_cols = referenced_same_row_columns(template, col_letter)
    for r in candidate_rows:
        coord = f"{col_letter}{r}"
        expected_formula = instantiate_row_formula(template, r)
        f_val = s_formulas.get(coord)
        v_val = merged_values.get(coord)
        inputs_ready = (
            all(
                not _is_empty(merged_values.get(f"{rc}{r}"))
                and not _is_error_val(merged_values.get(f"{rc}{r}"))
                for rc in ref_cols
            )
            if ref_cols
            else True
        )

        if f_val is None and _is_empty(v_val):
            if inputs_ready:
                auto_repair_coords.add((sheet_name, coord))
                findings.append(
                    Finding(
                        kind=FindingKind.MISSING_FORMULA,
                        severity=Severity.ERROR,
                        sheet=sheet_name,
                        location=coord,
                        message=(
                            f"Formula mancante in {coord}; "
                            f"atteso modello colonna '{expected_formula}'."
                        ),
                        auto_fixable=True,
                        proposed_action=FixAction.RESTORE_MISSING_FORMULA,
                        expected_value=expected_formula,
                        current_value="",
                    )
                )
        elif f_val is not None:
            if "#REF!" in _strip_string_literals(f_val) or _is_error_val(v_val):
                if inputs_ready:
                    auto_repair_coords.add((sheet_name, coord))
                    findings.append(
                        Finding(
                            kind=FindingKind.BROKEN_REFERENCE
                            if "#REF!" in f_val
                            else FindingKind.FORMULA_ERROR,
                            severity=Severity.ERROR,
                            sheet=sheet_name,
                            location=coord,
                            message=(
                                f"Formula errata/rotta in {coord} ({f_val}); "
                                f"ripristinabile a '{expected_formula}'."
                            ),
                            auto_fixable=True,
                            proposed_action=FixAction.REPAIR_BROKEN_FORMULA,
                            expected_value=expected_formula,
                            current_value=f_val,
                        )
                    )
            elif canonicalize_row_formula(f_val, r) != template:
                auto_repair_coords.add((sheet_name, coord))
                findings.append(
                    Finding(
                        kind=FindingKind.FORMULA_INCONSISTENCY,
                        severity=Severity.WARNING,
                        sheet=sheet_name,
                        location=coord,
                        message=(
                            f"Formula divergente in {coord} ('{f_val}' vs '{expected_formula}'); "
                            "richiede verifica."
                        ),
                        auto_fixable=rules.fix_inconsistent_formulas and inputs_ready,
                        proposed_action=(
                            FixAction.REPAIR_BROKEN_FORMULA
                            if rules.fix_inconsistent_formulas and inputs_ready
                            else None
                        ),
                        expected_value=expected_formula,
                        current_value=f_val,
                    )
                )
        else:
            # Non-empty hardcoded value inside a formula column
            auto_repair_coords.add((sheet_name, coord))
            findings.append(
                Finding(
                    kind=FindingKind.FORMULA_INCONSISTENCY,
                    severity=Severity.WARNING,
                    sheet=sheet_name,
                    location=coord,
                    message=(
                        f"Valore statico ({v_val!r}) al posto della formula '{expected_formula}'."
                    ),
                    auto_fixable=rules.fix_inconsistent_formulas and inputs_ready,
                    proposed_action=(
                        FixAction.RESTORE_MISSING_FORMULA
                        if rules.fix_inconsistent_formulas and inputs_ready
                        else None
                    ),
                    expected_value=expected_formula,
                    current_value=str(v_val),
                )
            )


def _detect_data_validation_issues(
    inspection: WorkbookInspection,
    formulas_by_sheet: dict[str, dict[str, str]],
    values_by_sheet: dict[str, dict[str, Any]],
    bounds_by_sheet: dict[str, tuple[int, int]],
    rules: RulesConfig,
) -> list[Finding]:
    findings: list[Finding] = []
    for dv in rules.data_validations:
        if dv.sheet != "*" and dv.sheet not in inspection.sheets:
            continue

        target_sheets = list(inspection.sheets) if dv.sheet == "*" else [dv.sheet]
        for target_sheet in target_sheets:
            s_vals = values_by_sheet.get(target_sheet, {})
            s_forms = formulas_by_sheet.get(target_sheet, {})
            max_r, _max_c = bounds_by_sheet.get(target_sheet, (0, 0))
            if max_r < dv.start_row:
                continue

            _validate_sheet_column(
                sheet_name=target_sheet,
                dv=dv,
                s_vals=s_vals,
                s_forms=s_forms,
                max_r=max_r,
                findings=findings,
            )

    return findings


def _validate_sheet_column(
    *,
    sheet_name: str,
    dv: Any,
    s_vals: dict[str, Any],
    s_forms: dict[str, str],
    max_r: int,
    findings: list[Finding],
) -> None:
    for r in range(dv.start_row, max_r + 1):
        # Skip completely blank trailing rows unless required check hits a populated row
        row_has_any = any(
            k.endswith(str(r)) and re.match(rf"^[A-Z]{{1,3}}{r}$", k)
            for k in s_vals
        )
        if not row_has_any:
            continue

        coord = f"{dv.column}{r}"
        if coord in s_forms:
            continue  # Never overwrite formulas via data-validation cleanup

        val = s_vals.get(coord)
        if _is_empty(val):
            if dv.required:
                findings.append(
                    Finding(
                        kind=FindingKind.DATA_VALIDATION,
                        severity=Severity.ERROR,
                        sheet=sheet_name,
                        location=coord,
                        message=f"Campo obbligatorio vuoto in {coord}.",
                        auto_fixable=False,
                    )
                )
            continue

        # Auto-fixable string normalization checks
        if isinstance(val, str):
            candidate = val
            trimmed = dv.trim_whitespace and (candidate != candidate.strip())
            if trimmed:
                candidate = candidate.strip()
                findings.append(
                    Finding(
                        kind=FindingKind.DATA_VALIDATION,
                        severity=Severity.WARNING,
                        sheet=sheet_name,
                        location=coord,
                        message=f"Spazi superflui rilevati in {coord}: {val!r}.",
                        auto_fixable=True,
                        proposed_action=FixAction.TRIM_WHITESPACE,
                        expected_value=candidate,
                        current_value=val,
                    )
                )
            if dv.normalize_case:
                cased = (
                    candidate.upper()
                    if dv.normalize_case == "upper"
                    else candidate.lower()
                    if dv.normalize_case == "lower"
                    else candidate.title()
                )
                if cased != candidate:
                    findings.append(
                        Finding(
                            kind=FindingKind.DATA_VALIDATION,
                            severity=Severity.WARNING,
                            sheet=sheet_name,
                            location=coord,
                            message=(
                                f"Formato maiuscole/minuscole non conforme in {coord}: {val!r}."
                            ),
                            auto_fixable=True,
                            proposed_action=FixAction.NORMALIZE_CASE,
                            expected_value=cased,
                            current_value=val,
                        )
                    )
                candidate = cased
            check_val: Any = candidate
        else:
            check_val = val

        # Type validation
        if dv.value_type == "number" and (
            isinstance(check_val, bool) or not isinstance(check_val, (int, float))
        ):
            findings.append(
                Finding(
                    kind=FindingKind.DATA_VALIDATION,
                    severity=Severity.ERROR,
                    sheet=sheet_name,
                    location=coord,
                    message=f"Valore non numerico in {coord}: {check_val!r}.",
                    auto_fixable=False,
                    current_value=str(check_val),
                )
            )
            continue
        if dv.value_type == "integer" and (
            isinstance(check_val, bool)
            or not isinstance(check_val, int)
            and not (isinstance(check_val, float) and check_val.is_integer())
        ):
            findings.append(
                Finding(
                    kind=FindingKind.DATA_VALIDATION,
                    severity=Severity.ERROR,
                    sheet=sheet_name,
                    location=coord,
                    message=f"Valore non intero in {coord}: {check_val!r}.",
                    auto_fixable=False,
                    current_value=str(check_val),
                )
            )
            continue
        if dv.value_type == "date" and not isinstance(check_val, (dt.date, dt.datetime)):
            findings.append(
                Finding(
                    kind=FindingKind.DATA_VALIDATION,
                    severity=Severity.ERROR,
                    sheet=sheet_name,
                    location=coord,
                    message=f"Data non valida in {coord}: {check_val!r}.",
                    auto_fixable=False,
                    current_value=str(check_val),
                )
            )
            continue

        if isinstance(check_val, (int, float)) and not isinstance(check_val, bool):
            if dv.min_value is not None and float(check_val) < dv.min_value:
                findings.append(
                    Finding(
                        kind=FindingKind.DATA_VALIDATION,
                        severity=Severity.ERROR,
                        sheet=sheet_name,
                        location=coord,
                        message=(
                            f"Valore {check_val} inferiore al minimo "
                            f"({dv.min_value}) in {coord}."
                        ),
                        auto_fixable=False,
                        current_value=str(check_val),
                    )
                )
            if dv.max_value is not None and float(check_val) > dv.max_value:
                findings.append(
                    Finding(
                        kind=FindingKind.DATA_VALIDATION,
                        severity=Severity.ERROR,
                        sheet=sheet_name,
                        location=coord,
                        message=(
                            f"Valore {check_val} superiore al massimo "
                            f"({dv.max_value}) in {coord}."
                        ),
                        auto_fixable=False,
                        current_value=str(check_val),
                    )
                )

        if dv.allowed_values and str(check_val) not in dv.allowed_values:
            findings.append(
                Finding(
                    kind=FindingKind.DATA_VALIDATION,
                    severity=Severity.ERROR,
                    sheet=sheet_name,
                    location=coord,
                    message=(
                        f"Valore '{check_val}' non ammesso in {coord}; "
                        f"consentiti: {', '.join(dv.allowed_values)}."
                    ),
                    auto_fixable=False,
                    current_value=str(check_val),
                )
            )

        if dv.regex and not re.match(dv.regex, str(check_val)):
            findings.append(
                Finding(
                    kind=FindingKind.DATA_VALIDATION,
                    severity=Severity.ERROR,
                    sheet=sheet_name,
                    location=coord,
                    message=f"Valore '{check_val}' non rispetta il pattern '{dv.regex}'.",
                    auto_fixable=False,
                    current_value=str(check_val),
                )
            )


def _detect_pivot_issues(
    inspection: WorkbookInspection,
    values_by_sheet: dict[str, dict[str, Any]],
    bounds_by_sheet: dict[str, tuple[int, int]],
    rules: RulesConfig,
) -> list[Finding]:
    findings: list[Finding] = []
    sheet_set = set(inspection.sheets)
    exp_by_name = {p.pivot_name: p for p in rules.pivot_expectations}

    for pivot in inspection.pivots:
        pivot_loc = f"{pivot.target_sheet}!{pivot.name}" if pivot.target_sheet else pivot.name
        if pivot.source_sheet and pivot.source_sheet not in sheet_set:
            findings.append(
                Finding(
                    kind=FindingKind.PIVOT_ISSUE,
                    severity=Severity.ERROR,
                    sheet=pivot.target_sheet or "(Pivot)",
                    location=pivot.name,
                    message=(
                        f"Pivot '{pivot.name}' punta a un foglio sorgente inesistente "
                        f"'{pivot.source_sheet}'."
                    ),
                    auto_fixable=False,
                )
            )
            continue

        # Check if contiguous populated rows on source_sheet exceed source_ref
        exp = exp_by_name.get(pivot.name)
        allow_expand = exp.auto_expand_source if exp else rules.auto_expand_pivots
        parsed_ref = _parse_range_ref(pivot.source_ref)
        if pivot.source_sheet and parsed_ref is not None:
            r1, c1, r2, c2 = parsed_ref
            s_vals = values_by_sheet.get(pivot.source_sheet, {})
            max_r, _max_c = bounds_by_sheet.get(pivot.source_sheet, (r2, c2))
            if max_r > r2:
                # Count contiguous populated rows matching the existing column span
                actual_end = r2
                for r in range(r2 + 1, max_r + 1):
                    row_vals = [
                        s_vals.get(f"{get_column_letter(c)}{r}") for c in range(c1, c2 + 1)
                    ]
                    if any(not _is_empty(v) for v in row_vals):
                        actual_end = r
                    else:
                        break
                if actual_end > r2:
                    new_ref = (
                        f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{actual_end}"
                    )
                    findings.append(
                        Finding(
                            kind=FindingKind.PIVOT_ISSUE,
                            severity=Severity.WARNING,
                            sheet=pivot.target_sheet or pivot.source_sheet,
                            location=pivot.name,
                            message=(
                                f"Pivot '{pivot.name}' copre '{pivot.source_ref}' ma "
                                f"'{pivot.source_sheet}' ha righe dati fino a riga {actual_end}."
                            ),
                            auto_fixable=allow_expand,
                            proposed_action=FixAction.EXPAND_PIVOT_SOURCE if allow_expand else None,
                            expected_value=f"{pivot.source_sheet}!{new_ref}",
                            current_value=f"{pivot.source_sheet}!{pivot.source_ref}",
                            metadata={
                                "pivot_name": pivot.name,
                                "target_sheet": pivot.target_sheet,
                                "source_sheet": pivot.source_sheet,
                                "new_ref": new_ref,
                            },
                        )
                    )

        # Check expected page filters from rules
        if exp and exp.expected_page_filters:
            pf_map = {pf.name: pf for pf in pivot.page_fields}
            for field_name, expected_val in exp.expected_page_filters.items():
                pf = pf_map.get(field_name)
                if pf is None:
                    findings.append(
                        Finding(
                            kind=FindingKind.PIVOT_ISSUE,
                            severity=Severity.ERROR,
                            sheet=pivot.target_sheet or "(Pivot)",
                            location=f"{pivot.name}:{field_name}",
                            message=(
                                f"Campo filtro pagina '{field_name}' assente "
                                f"nella pivot '{pivot.name}'."
                            ),
                            auto_fixable=False,
                        )
                    )
                    continue
                current_val = (
                    "(multipli)" if pf.multiple_items else (pf.selected_item or "(tutti)")
                )
                if pf.selected_item != expected_val or pf.multiple_items:
                    findings.append(
                        Finding(
                            kind=FindingKind.PIVOT_ISSUE,
                            severity=Severity.WARNING,
                            sheet=pivot.target_sheet or "(Pivot)",
                            location=f"{pivot.name}:{field_name}",
                            message=(
                                f"Filtro pagina '{field_name}' su '{pivot_loc}' impostato a "
                                f"'{current_val}' invece di '{expected_val}'."
                            ),
                            auto_fixable=True,
                            proposed_action=FixAction.UPDATE_PIVOT_FILTER,
                            expected_value=expected_val,
                            current_value=current_val,
                            metadata={
                                "pivot_name": pivot.name,
                                "target_sheet": pivot.target_sheet,
                                "field_name": field_name,
                            },
                        )
                    )

    return findings


def analyze_workbook(path: Path, rules: RulesConfig | None = None) -> AnalysisResult:
    """Analyze a workbook deterministically without modifying the input file."""
    t0 = time.perf_counter()
    active_rules = rules or RulesConfig()
    inspection = inspect_workbook_ooxml(path)
    findings: list[Finding] = []

    if not inspection.format_supported:
        findings.append(
            Finding(
                kind=FindingKind.UNSUPPORTED_FORMAT,
                severity=Severity.ERROR,
                sheet="(File)",
                location=path.name,
                message=inspection.error_message or "Formato file non supportato.",
                auto_fixable=False,
            )
        )
        return AnalysisResult(
            path=path,
            inspection=inspection,
            findings=tuple(findings),
            elapsed_seconds=time.perf_counter() - t0,
        )

    if inspection.is_encrypted:
        findings.append(
            Finding(
                kind=FindingKind.ENCRYPTED_FILE,
                severity=Severity.ERROR,
                sheet="(File)",
                location=path.name,
                message=inspection.error_message or "File protetto/crittografato.",
                auto_fixable=False,
            )
        )
        return AnalysisResult(
            path=path,
            inspection=inspection,
            findings=tuple(findings),
            elapsed_seconds=time.perf_counter() - t0,
        )

    if not inspection.is_valid_zip:
        findings.append(
            Finding(
                kind=FindingKind.CORRUPTED_FILE,
                severity=Severity.ERROR,
                sheet="(File)",
                location=path.name,
                message=inspection.error_message or "Workbook corrotto.",
                auto_fixable=False,
            )
        )
        return AnalysisResult(
            path=path,
            inspection=inspection,
            findings=tuple(findings),
            elapsed_seconds=time.perf_counter() - t0,
        )

    try:
        formulas_by_sheet, values_by_sheet, bounds_by_sheet = _load_openpyxl_snapshots(path)
    except Exception as exc:
        findings.append(
            Finding(
                kind=FindingKind.CORRUPTED_FILE,
                severity=Severity.ERROR,
                sheet="(File)",
                location=path.name,
                message=f"Impossibile leggere i fogli del workbook: {exc}",
                auto_fixable=False,
            )
        )
        return AnalysisResult(
            path=path,
            inspection=inspection,
            findings=tuple(findings),
            elapsed_seconds=time.perf_counter() - t0,
        )

    findings.extend(
        _detect_formula_and_reference_issues(
            inspection, formulas_by_sheet, values_by_sheet, bounds_by_sheet, active_rules
        )
    )
    findings.extend(
        _detect_data_validation_issues(
            inspection, formulas_by_sheet, values_by_sheet, bounds_by_sheet, active_rules
        )
    )
    findings.extend(
        _detect_pivot_issues(inspection, values_by_sheet, bounds_by_sheet, active_rules)
    )

    return AnalysisResult(
        path=path,
        inspection=inspection,
        findings=tuple(findings),
        elapsed_seconds=time.perf_counter() - t0,
    )
