"""Strictly gated OpenPyXL fallback fixer for simple .xlsx workbooks without COM."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from excelguard.models import AppliedFix, CorrectionPlan, FixAction, WorkbookInspection


class UnsupportedWithoutComError(RuntimeError):
    """Raised when a workbook has features requiring native Excel COM."""


def apply_fixes_via_openpyxl(
    work_path: Path,
    plan: CorrectionPlan,
    inspection: WorkbookInspection,
) -> list[AppliedFix]:
    """Apply simple cell fixes via openpyxl ONLY if workbook has no pivots/charts/macros."""
    if not inspection.is_simple_xlsx:
        raise UnsupportedWithoutComError(
            "Il workbook contiene pivot, grafici, disegni o macro VBA: richiede Excel COM."
        )

    applied: list[AppliedFix] = []
    keep_vba = work_path.suffix.lower() == ".xlsm"
    wb = openpyxl.load_workbook(work_path, keep_vba=keep_vba)
    try:
        for fix in plan.planned_fixes:
            if fix.action in (
                FixAction.RESTORE_MISSING_FORMULA,
                FixAction.REPAIR_BROKEN_FORMULA,
                FixAction.TRIM_WHITESPACE,
                FixAction.NORMALIZE_CASE,
            ):
                ws = wb[fix.sheet]
                ws[fix.location] = fix.after
                applied.append(
                    AppliedFix(
                        action=fix.action,
                        sheet=fix.sheet,
                        location=fix.location,
                        before=fix.before,
                        after=fix.after,
                        succeeded=True,
                        detail="Modifica applicata via openpyxl (senza ricalcolo Excel).",
                    )
                )
            else:
                raise UnsupportedWithoutComError(
                    f"L'azione '{fix.action.value}' richiede Microsoft Excel COM."
                )
        wb.save(work_path)
    finally:
        wb.close()
    return applied
