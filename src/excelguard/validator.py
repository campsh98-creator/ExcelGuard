"""Strictly independent post-correction workbook validator."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple

from excelguard.models import (
    Finding,
    FixAction,
    PivotInspection,
    PlannedFix,
    ValidationCheck,
    ValidationResult,
    WorkbookStatus,
)
from excelguard.ooxml_inspector import inspect_workbook_ooxml, sha256_file


def _norm_formula(val: str | None) -> str:
    if val is None:
        return ""
    return "".join(val.split()).upper()


def _values_equivalent(a: Any, b: Any) -> bool:
    if a is None and b is None:
        return True
    if isinstance(a, bool) or isinstance(b, bool):
        return a is b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(float(a) - float(b)) <= 1e-9
    return a == b


def _read_formulas_and_values(
    path: Path,
) -> tuple[dict[str, dict[str, str]], dict[str, dict[str, Any]]]:
    formulas: dict[str, dict[str, str]] = {}
    values: dict[str, dict[str, Any]] = {}

    wb_f = openpyxl.load_workbook(path, data_only=False, read_only=True)
    try:
        for sname in wb_f.sheetnames:
            ws = wb_f[sname]
            s_f: dict[str, str] = {}
            s_v: dict[str, Any] = {}
            for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                for c_idx, val in enumerate(row, start=1):
                    if val is None:
                        continue
                    coord = f"{get_column_letter(c_idx)}{r_idx}"
                    if isinstance(val, str) and val.startswith("="):
                        s_f[coord] = val
                    else:
                        s_v[coord] = val
            formulas[sname] = s_f
            values[sname] = s_v
    finally:
        wb_f.close()
    return formulas, values


def _pivot_display_coords(
    orig_pivots: tuple[PivotInspection, ...],
    out_pivots: tuple[PivotInspection, ...],
    modified_pivots: set[str],
) -> set[tuple[str, str]]:
    """Return rendered cell coordinates belonging to modified pivot tables (incl. page filters)."""
    coords: set[tuple[str, str]] = set()
    if not modified_pivots:
        return coords
    for pt in (*orig_pivots, *out_pivots):
        if pt.name not in modified_pivots or not pt.target_sheet or ":" not in pt.location_ref:
            continue
        try:
            start_str, end_str = pt.location_ref.split(":", 1)
            r1, c1 = coordinate_to_tuple(start_str.replace("$", "").strip())
            r2, c2 = coordinate_to_tuple(end_str.replace("$", "").strip())
        except Exception:
            continue
        top_row = max(1, min(r1, r2) - len(pt.page_fields) - 2)
        bot_row = max(r1, r2)
        left_col = min(c1, c2)
        right_col = max(c1, c2)
        for r in range(top_row, bot_row + 1):
            for c in range(left_col, right_col + 1):
                coords.add((pt.target_sheet, f"{get_column_letter(c)}{r}"))
    return coords


def validate_output(
    *,
    original_path: Path,
    output_path: Path,
    original_sha256: str,
    planned_fixes: tuple[PlannedFix, ...],
    manual_review_findings: tuple[Finding, ...],
    expected_unchanged: bool,
    used_com: bool,
) -> ValidationResult:
    """Independently verify original immutability, output integrity, fixes, and preservation."""
    checks: list[ValidationCheck] = []

    # 1. Original file immutability
    current_orig_sha = sha256_file(original_path)
    orig_ok = current_orig_sha == original_sha256
    checks.append(
        ValidationCheck(
            name="original_immutability",
            passed=orig_ok,
            detail=(
                "SHA-256 originale invariato."
                if orig_ok
                else (
                    f"SHA-256 originale alterato: atteso {original_sha256}, "
                    f"trovato {current_orig_sha}."
                )
            ),
        )
    )

    # 2. Output integrity
    out_insp = inspect_workbook_ooxml(output_path)
    out_sha = out_insp.sha256
    integrity_ok = out_insp.is_valid_zip and not out_insp.is_encrypted
    checks.append(
        ValidationCheck(
            name="output_integrity",
            passed=integrity_ok,
            detail=(
                "Archivio OOXML di output valido."
                if integrity_ok
                else (out_insp.error_message or "Output non valido o corrotto.")
            ),
        )
    )
    if not integrity_ok:
        return ValidationResult(
            status=WorkbookStatus.ERRORE,
            checks=tuple(checks),
            original_sha256_verified=orig_ok,
            output_sha256=out_sha,
            summary="Validazione fallita: workbook di output corrotto.",
        )

    # 3. Byte-identical guarantee for clean/unchanged workbooks
    if expected_unchanged:
        identical = out_sha == original_sha256
        checks.append(
            ValidationCheck(
                name="byte_identical_if_clean",
                passed=identical,
                detail=(
                    "Copia identica byte-per-byte confermata."
                    if identical
                    else "Attesa copia byte-identica ma l'hash SHA-256 differisce."
                ),
            )
        )
        if not identical:
            return ValidationResult(
                status=WorkbookStatus.DA_VERIFICARE,
                checks=tuple(checks),
                original_sha256_verified=orig_ok,
                output_sha256=out_sha,
                summary="Copia di output non identica all'originale.",
            )
        if not orig_ok:
            return ValidationResult(
                status=WorkbookStatus.ERRORE,
                checks=tuple(checks),
                original_sha256_verified=orig_ok,
                output_sha256=out_sha,
                summary="Integrità file originale violata.",
            )
        status = (
            WorkbookStatus.REVISIONE_MANUALE
            if manual_review_findings
            else WorkbookStatus.GIA_CORRETTO
        )
        return ValidationResult(
            status=status,
            checks=tuple(checks),
            original_sha256_verified=orig_ok,
            output_sha256=out_sha,
            summary=(
                "Workbook invariato; presenti segnalazioni per revisione manuale."
                if manual_review_findings
                else "Workbook già conforme (identico byte-per-byte)."
            ),
        )

    # 4. Read both original and output independently
    orig_insp = inspect_workbook_ooxml(original_path)
    orig_formulas, orig_values = _read_formulas_and_values(original_path)
    out_formulas, out_values = _read_formulas_and_values(output_path)

    # Verify planned fixes independently
    requires_recalc = False
    fix_failures: list[str] = []
    fixed_cell_coords: set[tuple[str, str]] = set()

    for fix in planned_fixes:
        if fix.action in (FixAction.RESTORE_MISSING_FORMULA, FixAction.REPAIR_BROKEN_FORMULA):
            fixed_cell_coords.add((fix.sheet, fix.location))
            actual_f = out_formulas.get(fix.sheet, {}).get(fix.location)
            if _norm_formula(actual_f) != _norm_formula(fix.after):
                fix_failures.append(
                    f"{fix.sheet}!{fix.location}: formula attesa "
                    f"'{fix.after}', trovata '{actual_f}'."
                )
                continue
            snap = out_insp.cells.get(fix.sheet, {}).get(fix.location)
            if snap is not None and snap.is_error:
                fix_failures.append(
                    f"{fix.sheet}!{fix.location}: formula ricalcolata in errore '{snap.value}'."
                )
            elif snap is None or snap.value is None:
                # Formula has no cached value (e.g., openpyxl fallback without Excel recalculation)
                if used_com:
                    fix_failures.append(
                        f"{fix.sheet}!{fix.location}: valore ricalcolato mancante dopo Excel COM."
                    )
                else:
                    requires_recalc = True

        elif fix.action in (FixAction.TRIM_WHITESPACE, FixAction.NORMALIZE_CASE):
            fixed_cell_coords.add((fix.sheet, fix.location))
            actual_v = out_values.get(fix.sheet, {}).get(fix.location)
            if not _values_equivalent(actual_v, fix.after):
                fix_failures.append(
                    f"{fix.sheet}!{fix.location}: valore atteso "
                    f"{fix.after!r}, trovato {actual_v!r}."
                )

        elif fix.action == FixAction.EXPAND_PIVOT_SOURCE:
            pname = str(fix.metadata.get("pivot_name", fix.location))
            expected_ref = str(fix.metadata.get("new_ref", "")).replace("$", "").upper()
            pt = next((p for p in out_insp.pivots if p.name == pname), None)
            if pt is None:
                fix_failures.append(f"Pivot '{pname}' assente nell'output.")
            elif pt.source_ref.replace("$", "").upper() != expected_ref:
                fix_failures.append(
                    f"Pivot '{pname}': source_ref atteso "
                    f"'{expected_ref}', trovato '{pt.source_ref}'."
                )

        elif fix.action == FixAction.UPDATE_PIVOT_FILTER:
            pname = str(fix.metadata.get("pivot_name", ""))
            fname = str(fix.metadata.get("field_name", ""))
            pt = next((p for p in out_insp.pivots if p.name == pname), None)
            if pt is None:
                fix_failures.append(f"Pivot '{pname}' assente nell'output.")
            else:
                pf = next((f for f in pt.page_fields if f.name == fname), None)
                if pf is None or pf.multiple_items or pf.selected_item != fix.after:
                    actual_sel = (
                        "(multipli)"
                        if (pf and pf.multiple_items)
                        else (pf.selected_item if pf else "(assente)")
                    )
                    fix_failures.append(
                        f"Pivot '{pname}' filtro '{fname}': "
                        f"atteso '{fix.after}', trovato '{actual_sel}'."
                    )

        elif fix.action == FixAction.REFRESH_PIVOT:
            pname = str(fix.metadata.get("pivot_name", fix.location))
            pt = next((p for p in out_insp.pivots if p.name == pname), None)
            if pt is None or not pt.location_ref:
                fix_failures.append(f"Pivot '{pname}' non più valida dopo refresh.")

    fixes_ok = len(fix_failures) == 0
    checks.append(
        ValidationCheck(
            name="planned_fixes_applied",
            passed=fixes_ok,
            detail=(
                f"Tutte le {len(planned_fixes)} correzioni verificate."
                if fixes_ok
                else " | ".join(fix_failures)
            ),
        )
    )

    # 5. Unaffected components preservation
    preservation_issues: list[str] = []
    if out_insp.sheets != orig_insp.sheets:
        preservation_issues.append(
            f"Ordine/nomi fogli modificati: {orig_insp.sheets} -> {out_insp.sheets}"
        )
    if len(out_insp.pivots) != len(orig_insp.pivots):
        preservation_issues.append(
            f"Numero pivot cambiato: {len(orig_insp.pivots)} -> {len(out_insp.pivots)}"
        )
    if len(out_insp.chart_parts) != len(orig_insp.chart_parts):
        preservation_issues.append(
            f"Numero grafici cambiato: {len(orig_insp.chart_parts)} -> {len(out_insp.chart_parts)}"
        )
    if out_insp.has_vba_macros != orig_insp.has_vba_macros:
        preservation_issues.append(
            f"Macro VBA modificate: {orig_insp.has_vba_macros} -> {out_insp.has_vba_macros}"
        )

    modified_pivots: set[str] = {
        str(fix.metadata.get("pivot_name", fix.location))
        for fix in planned_fixes
        if fix.action
        in (FixAction.EXPAND_PIVOT_SOURCE, FixAction.UPDATE_PIVOT_FILTER, FixAction.REFRESH_PIVOT)
    }
    pivot_display_coords = _pivot_display_coords(
        orig_insp.pivots, out_insp.pivots, modified_pivots
    )

    for sheet in orig_insp.sheets:
        if sheet not in out_insp.sheets:
            continue
        o_f = orig_formulas.get(sheet, {})
        n_f = out_formulas.get(sheet, {})
        o_v = orig_values.get(sheet, {})
        n_v = out_values.get(sheet, {})

        for coord in set(o_f.keys()) | set(n_f.keys()):
            if (sheet, coord) in fixed_cell_coords:
                continue
            if _norm_formula(o_f.get(coord)) != _norm_formula(n_f.get(coord)):
                preservation_issues.append(
                    f"Formula non interessata alterata in {sheet}!{coord}: "
                    f"{o_f.get(coord)!r} -> {n_f.get(coord)!r}"
                )

        for coord in set(o_v.keys()) | set(n_v.keys()):
            if (sheet, coord) in fixed_cell_coords or (sheet, coord) in pivot_display_coords:
                continue
            if coord in o_f or coord in n_f:
                continue
            if not _values_equivalent(o_v.get(coord), n_v.get(coord)):
                preservation_issues.append(
                    f"Valore non interessato alterato in {sheet}!{coord}: "
                    f"{o_v.get(coord)!r} -> {n_v.get(coord)!r}"
                )

        # Check for newly introduced error cells
        orig_sheet_cells = orig_insp.cells.get(sheet, {})
        out_sheet_cells = out_insp.cells.get(sheet, {})
        for coord, snap in out_sheet_cells.items():
            if snap.is_error:
                was_error = (
                    coord in orig_sheet_cells and orig_sheet_cells[coord].is_error
                )
                if not was_error:
                    preservation_issues.append(
                        f"Nuovo errore introdotto in {sheet}!{coord}: {snap.value}"
                    )

    preserved_ok = len(preservation_issues) == 0
    checks.append(
        ValidationCheck(
            name="unaffected_components_preserved",
            passed=preserved_ok,
            detail=(
                "Tutti i fogli, formule non modificate, valori, pivot, grafici e macro preservati."
                if preserved_ok
                else " | ".join(preservation_issues[:5])
            ),
        )
    )

    if requires_recalc:
        checks.append(
            ValidationCheck(
                name="formula_recalculation_cached",
                passed=False,
                detail=(
                    "Formule scritte senza Excel COM: valori cache assenti, "
                    "richiede apertura/ricalcolo in Excel."
                ),
            )
        )

    all_ok = all(c.passed for c in checks)
    if not orig_ok:
        status = WorkbookStatus.ERRORE
        summary = "Errore critico: il file originale è stato modificato."
    elif not all_ok:
        status = WorkbookStatus.DA_VERIFICARE
        summary = "Validazione indipendente non superata completamente."
    elif manual_review_findings:
        status = WorkbookStatus.REVISIONE_MANUALE
        summary = (
            "Correzioni automatiche validate, ma permangono anomalie "
            "che richiedono revisione manuale."
        )
    else:
        status = WorkbookStatus.VALIDATO
        summary = "Tutte le correzioni applicate e validate indipendentemente."

    return ValidationResult(
        status=status,
        checks=tuple(checks),
        original_sha256_verified=orig_ok,
        output_sha256=out_sha,
        summary=summary,
    )
