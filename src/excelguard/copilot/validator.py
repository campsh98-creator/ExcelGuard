"""Read back every generated sheet before publishing a Copilot workbook."""

from __future__ import annotations

import datetime as dt
import math
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.chart import BarChart, LineChart, PieChart
from openpyxl.utils import get_column_letter

from excelguard.copilot.models import ExecutionPlan
from excelguard.copilot.models import OperationType as Op
from excelguard.models import ValidationCheck, ValidationResult, WorkbookStatus
from excelguard.ooxml_inspector import inspect_workbook_ooxml, sha256_file

GeneratedTables = dict[str, tuple[list[str], list[dict[str, Any]], set[str]]]


def _equals(actual: Any, expected: Any) -> bool:
    if isinstance(expected, dt.datetime) and isinstance(actual, dt.datetime):
        return actual == expected
    if isinstance(expected, dt.date) and isinstance(actual, dt.datetime):
        return actual.date() == expected
    if type(actual) in (float, int) and type(expected) in (float, int):
        return math.isclose(actual, expected, rel_tol=1e-10, abs_tol=1e-8)
    return (
        type(actual) is type(expected) and actual == expected or actual is None and expected == ""
    )


def _total_value(value: Any) -> float | None:
    if type(value) in (int, float):
        return float(value)
    # Excel's SUM over a range ignores cells storing text.
    return None


def _check_data_sheets(
    formulas: openpyxl.Workbook,
    values: openpyxl.Workbook,
    expected_tables: GeneratedTables,
    output_options: dict[str, dict[str, Any]],
    *,
    used_com: bool,
) -> list[str]:
    issues = []
    for name, (headers, rows, formula_cols) in expected_tables.items():
        if name not in formulas.sheetnames:
            issues.append(f"Foglio mancante: {name}.")
            continue
        worksheet = formulas[name]
        data = values[name]
        options = output_options.get(name, {})
        values_only = options.get("values_only", False)
        if values_only:
            formula_cols = set()
        end_row = len(rows) + 1
        has_total = bool(options.get("totals_row") and (rows or "total_label" in options))
        if tuple(cell.value for cell in worksheet[1]) != tuple(headers):
            issues.append(f"Intestazioni non corrispondenti nel foglio '{name}'.")
        if worksheet.max_row != end_row + int(has_total):
            issues.append(f"Numero di righe diverso dal previsto nel foglio '{name}'.")
        if options.get("formatted", True) and (
            worksheet.freeze_panes != "A2"
            or not all(cell.font.bold for cell in worksheet[1])
            or worksheet.auto_filter.ref != f"A1:{get_column_letter(len(headers))}{end_row}"
        ):
            issues.append(f"Formattazione o filtro del foglio '{name}' mancante.")
        formula_rows = worksheet.iter_rows(min_row=2, max_row=end_row, max_col=len(headers))
        value_rows = data.iter_rows(
            min_row=2, max_row=end_row, max_col=len(headers), values_only=True
        )
        for record, formula_row, actual_values in zip(rows, formula_rows, value_rows, strict=True):
            for column, cell, actual in zip(headers, formula_row, actual_values, strict=True):
                expected = record.get(column)
                if values_only and cell.data_type == "f":
                    issues.append(f"Formula inattesa in {name}!{cell.coordinate}.")
                elif column in formula_cols and cell.data_type != "f":
                    issues.append(f"Formula mancante in {name}!{cell.coordinate}.")
                elif (
                    column not in formula_cols or used_com or actual is not None
                    or "values_only" in options
                ) and not _equals(
                    actual, expected
                ):
                    issues.append(f"Valore diverso dal previsto in {name}!{cell.coordinate}.")
                if len(issues) >= 12:
                    return issues
        if has_total:
            if worksheet.cell(end_row + 1, 1).value != options.get("total_label", "Totale"):
                issues.append(f"Riga Totale mancante in '{name}'.")
            for column_idx, header in enumerate(headers[1:], 2):
                let = get_column_letter(column_idx)
                cell = worksheet.cell(end_row + 1, column_idx)
                numeric = [n for row in rows if (n := _total_value(row.get(header))) is not None]
                multipliers = options.get("total_multipliers")
                if multipliers is None:
                    expects_sum = bool(numeric) and not header.casefold().startswith(
                        ("media_", "avg_")
                    )
                    factor = 1
                else:
                    expects_sum = header in multipliers
                    factor = multipliers.get(header, 1)
                expected_total = math.fsum(numeric) * factor if expects_sum else None
                if expects_sum and not values_only:
                    expected_cell = f"=SUM({let}2:{let}{end_row})" if rows else "=0"
                    if factor != 1:
                        expected_cell += f"*({factor})"
                else:
                    expected_cell = expected_total
                if not _equals(cell.value, expected_cell):
                    issues.append(
                        f"Totale non corrispondente in {name}!{cell.coordinate}."
                    )
                elif (
                    expects_sum
                    and (used_com or "values_only" in options)
                    and not _equals(data[cell.coordinate].value, expected_total)
                ):
                    issues.append(
                        f"Totale calcolato non corrispondente in {name}!{cell.coordinate}."
                    )
    return issues


def validate_copilot_output(
    *,
    plan: ExecutionPlan,
    source_sha256s: dict[str, str],
    output_path: Path,
    expected_sheets: tuple[str, ...],
    expected_tables: GeneratedTables,
    used_com: bool,
) -> ValidationResult:
    """Verify source preservation, correct output data, totals, charts and native pivots."""
    source_ok = all(
        Path(path).is_file() and sha256_file(Path(path)) == digest
        for path, digest in source_sha256s.items()
    )
    inspection = inspect_workbook_ooxml(output_path)
    integrity_ok = inspection.is_valid_zip and not inspection.is_encrypted
    checks = [
        ValidationCheck("originals_immutability", source_ok, "SHA-256 delle sorgenti verificati."),
        ValidationCheck(
            "output_integrity",
            integrity_ok,
            inspection.error_message or "Archivio OOXML verificato.",
        ),
    ]
    if not (source_ok and integrity_ok):
        return ValidationResult(
            status=WorkbookStatus.ERRORE,
            checks=tuple(checks),
            original_sha256_verified=source_ok,
            output_sha256=inspection.sha256,
            summary="Sorgente alterata o archivio di output non valido.",
        )

    expected = set(expected_sheets)
    if plan.mode == "transform_existing":
        expected.update(inspect_workbook_ooxml(plan.source_workbooks[0]).sheets)
    missing = expected.difference(inspection.sheets)
    checks.append(
        ValidationCheck(
            "expected_sheets_present",
            not missing,
            f"Fogli mancanti: {', '.join(sorted(missing))}"
            if missing
            else "Fogli richiesti presenti.",
        )
    )
    errors = [
        f"{sheet}!{cell}"
        for sheet, cells in inspection.cells.items()
        for cell, snapshot in cells.items()
        if snapshot.is_error
    ]
    checks.append(
        ValidationCheck(
            "no_formula_errors",
            not errors,
            f"Errori Excel: {', '.join(errors[:5])}"
            if errors
            else "Nessun errore di formula nei dati salvati.",
        )
    )

    formulas = openpyxl.load_workbook(output_path)
    values = openpyxl.load_workbook(output_path, data_only=True)
    try:
        options = {
            op.params["sheet_name"]: op.params for op in plan.operations if op.op is Op.CREATE_SHEET
        }
        discrepancies = _check_data_sheets(
            formulas, values, expected_tables, options, used_com=used_com
        )
        checks.append(
            ValidationCheck(
                "sheet_data_and_totals",
                not discrepancies,
                " | ".join(discrepancies[:5])
                if discrepancies
                else "Valori, formule dei totali e formattazione verificati.",
            )
        )
        for op in plan.operations:
            if op.op is Op.ADD_CHART:
                name = op.params["sheet_name"]
                kind = {"bar": BarChart, "pie": PieChart, "line": LineChart}[
                    op.params.get("chart_type", "bar")
                ]
                present = name in formulas.sheetnames and any(
                    isinstance(chart, kind) for chart in formulas[name]._charts
                )
                checks.append(
                    ValidationCheck(
                        "chart_present", present, f"Grafico {kind.__name__} in '{name}'."
                    )
                )
            elif op.op is Op.ADD_PIVOT:
                name = op.params["target_sheet"]
                present = name in formulas.sheetnames and any(
                    pivot.name == op.params.get("pivot_name", "CopilotPivot")
                    and pivot.cache.cacheSource.worksheetSource.sheet == op.params["source_sheet"]
                    for pivot in formulas[name]._pivots
                )
                checks.append(
                    ValidationCheck("pivot_present", present, f"PivotTable nativa in '{name}'.")
                )
    finally:
        formulas.close()
        values.close()
    failures = [check for check in checks if not check.passed]
    if not failures:
        status = WorkbookStatus.VALIDATO
        summary = "Workbook generato e verificato rispetto al piano e alle istruzioni originali."
    elif not used_com and all(check.name == "pivot_present" for check in failures):
        status = WorkbookStatus.REVISIONE_MANUALE
        summary = "PivotTable assente. Usa Excel COM o installa il supporto pivot locale."
    else:
        status = WorkbookStatus.DA_VERIFICARE
        summary = "Uno o più controlli sul workbook di output sono falliti."
    return ValidationResult(
        status=status,
        checks=tuple(checks),
        original_sha256_verified=source_ok,
        output_sha256=inspection.sha256,
        summary=summary,
    )
