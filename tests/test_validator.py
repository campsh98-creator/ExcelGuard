"""Tests for the strictly independent post-correction validator."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from excelguard.models import Finding, FindingKind, FixAction, PlannedFix, Severity, WorkbookStatus
from excelguard.ooxml_inspector import sha256_file
from excelguard.validator import validate_output


def _build_simple_wb(path: Path, a2_val: object = "  abc ", formula_d2: str = "=B2*C2") -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Foglio1"
    ws["A1"] = "Codice"
    ws["B1"] = "Qta"
    ws["C1"] = "Prezzo"
    ws["D1"] = "Totale"
    ws["A2"] = a2_val
    ws["B2"] = 3
    ws["C2"] = 10
    ws["D2"] = formula_d2
    wb.save(path)
    wb.close()


def test_validator_detects_tampered_unaffected_cell(tmp_path: Path) -> None:
    orig = tmp_path / "orig.xlsx"
    out = tmp_path / "out.xlsx"
    _build_simple_wb(orig, a2_val="  abc ")
    _build_simple_wb(out, a2_val="ABC")

    # Tamper with unaffected cell B2 in output!
    wb = openpyxl.load_workbook(out)
    wb["Foglio1"]["B2"] = 999
    wb.save(out)
    wb.close()

    res = validate_output(
        original_path=orig,
        output_path=out,
        original_sha256=sha256_file(orig),
        planned_fixes=(
            PlannedFix(
                action=FixAction.NORMALIZE_CASE,
                sheet="Foglio1",
                location="A2",
                description="trim+upper",
                before="  abc ",
                after="ABC",
            ),
        ),
        manual_review_findings=(),
        expected_unchanged=False,
        used_com=False,
    )
    assert res.status == WorkbookStatus.DA_VERIFICARE
    assert any(c.name == "unaffected_components_preserved" and not c.passed for c in res.checks)


def test_validator_never_returns_validato_when_manual_review_exists(tmp_path: Path) -> None:
    orig = tmp_path / "orig.xlsx"
    out = tmp_path / "out.xlsx"
    _build_simple_wb(orig, a2_val="  abc ")
    _build_simple_wb(out, a2_val="ABC")

    manual = (
        Finding(
            kind=FindingKind.DATA_VALIDATION,
            severity=Severity.ERROR,
            sheet="Foglio1",
            location="B2",
            message="Valore fuori soglia",
            auto_fixable=False,
        ),
    )
    res = validate_output(
        original_path=orig,
        output_path=out,
        original_sha256=sha256_file(orig),
        planned_fixes=(
            PlannedFix(
                action=FixAction.NORMALIZE_CASE,
                sheet="Foglio1",
                location="A2",
                description="trim+upper",
                before="  abc ",
                after="ABC",
            ),
        ),
        manual_review_findings=manual,
        expected_unchanged=False,
        used_com=False,
    )
    assert res.status == WorkbookStatus.REVISIONE_MANUALE


def test_validator_flags_unrecalculated_formula_without_com(tmp_path: Path) -> None:
    orig = tmp_path / "orig.xlsx"
    out = tmp_path / "out.xlsx"
    _build_simple_wb(orig, formula_d2="=#REF!*C2")
    _build_simple_wb(out, formula_d2="=B2*C2")

    res = validate_output(
        original_path=orig,
        output_path=out,
        original_sha256=sha256_file(orig),
        planned_fixes=(
            PlannedFix(
                action=FixAction.REPAIR_BROKEN_FORMULA,
                sheet="Foglio1",
                location="D2",
                description="repair",
                before="=#REF!*C2",
                after="=B2*C2",
            ),
        ),
        manual_review_findings=(),
        expected_unchanged=False,
        used_com=False,
    )
    # Without COM cached calculation, validator refuses false VALIDATO
    assert res.status == WorkbookStatus.DA_VERIFICARE
