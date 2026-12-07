"""Tests for deterministic CorrectionPlan builder and COM safety gating."""

from __future__ import annotations

from pathlib import Path

from excelguard.models import (
    AnalysisResult,
    Finding,
    FindingKind,
    FixAction,
    PivotInspection,
    Severity,
    WorkbookInspection,
)
from excelguard.planner import build_correction_plan


def _make_analysis(
    *,
    has_pivot: bool = False,
    findings: tuple[Finding, ...] = (),
) -> AnalysisResult:
    pivots = (
        (
            PivotInspection(
                name="Pivot1",
                target_sheet="Riepilogo",
                location_ref="A3:B10",
                source_sheet="Dati",
                source_ref="A1:C5",
            ),
        )
        if has_pivot
        else ()
    )
    insp = WorkbookInspection(
        path=Path("dummy.xlsx"),
        sha256="a" * 64,
        is_valid_zip=True,
        is_encrypted=False,
        format_supported=True,
        sheets=("Dati", "Riepilogo") if has_pivot else ("Dati",),
        pivots=pivots,
    )
    return AnalysisResult(
        path=Path("dummy.xlsx"),
        inspection=insp,
        findings=findings,
        elapsed_seconds=0.01,
    )


def test_clean_workbook_plans_no_changes() -> None:
    plan = build_correction_plan(_make_analysis(), com_available=False)
    assert plan.no_changes_needed
    assert plan.planned_fixes == ()
    assert plan.manual_review_findings == ()


def test_complex_workbook_fails_safe_when_com_unavailable() -> None:
    finding = Finding(
        kind=FindingKind.MISSING_FORMULA,
        severity=Severity.ERROR,
        sheet="Dati",
        location="D5",
        message="Formula mancante",
        auto_fixable=True,
        proposed_action=FixAction.RESTORE_MISSING_FORMULA,
        expected_value="=B5*C5",
        current_value="",
    )
    plan = build_correction_plan(
        _make_analysis(has_pivot=True, findings=(finding,)), com_available=False
    )
    assert plan.planned_fixes == ()
    assert len(plan.manual_review_findings) == 2
    assert any(
        f.location == "D5" and "Excel COM" in f.message for f in plan.manual_review_findings
    )


def test_coalesces_trim_and_case_for_same_cell() -> None:
    f1 = Finding(
        kind=FindingKind.DATA_VALIDATION,
        severity=Severity.WARNING,
        sheet="Inv",
        location="A2",
        message="Spazi",
        auto_fixable=True,
        proposed_action=FixAction.TRIM_WHITESPACE,
        expected_value="sku-1",
        current_value=" sku-1 ",
    )
    f2 = Finding(
        kind=FindingKind.DATA_VALIDATION,
        severity=Severity.WARNING,
        sheet="Inv",
        location="A2",
        message="Case",
        auto_fixable=True,
        proposed_action=FixAction.NORMALIZE_CASE,
        expected_value="SKU-1",
        current_value=" sku-1 ",
    )
    plan = build_correction_plan(_make_analysis(findings=(f1, f2)), com_available=False)
    assert len(plan.planned_fixes) == 1
    assert plan.planned_fixes[0].before == " sku-1 "
    assert plan.planned_fixes[0].after == "SKU-1"
