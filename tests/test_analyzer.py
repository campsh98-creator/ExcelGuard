"""Tests for deterministic analyzer: errors, broken refs, formula columns, data validation."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from excelguard.analyzer import analyze_workbook, canonicalize_row_formula
from excelguard.models import FindingKind, FixAction, RulesConfig
from excelguard.rules import load_rules


def test_canonicalize_row_formula_respects_anchors_and_strings() -> None:
    assert canonicalize_row_formula("=B5*C5", 5) == "=B{row}*C{row}"
    assert canonicalize_row_formula("=$B5*$E$1", 5) == "=$B{row}*$E$1"
    assert canonicalize_row_formula('=IF(A5="5",B5,0)', 5) == '=IF(A{row}="5",B{row},0)'


def test_missing_formula_and_broken_ref_excludes_total_row(tmp_path: Path) -> None:
    p = tmp_path / "table.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Vendite"
    ws.append(["Prodotto", "Qta", "Prezzo", "Totale"])
    for r in range(2, 9):
        if r == 5:
            f = None  # missing formula
        elif r == 7:
            f = "=#REF!*C7"  # broken formula
        else:
            f = f"=B{r}*C{r}"
        ws.append([f"Item {r}", r, 10, f])
    # Total row must NEVER be overwritten with =B9*C9!
    ws.append(["Totale", "=SUM(B2:B8)", None, "=SUM(D2:D8)"])
    wb.save(p)
    wb.close()

    res = analyze_workbook(p)
    locs = {(f.location, f.kind, f.proposed_action) for f in res.findings}
    assert ("D5", FindingKind.MISSING_FORMULA, FixAction.RESTORE_MISSING_FORMULA) in locs
    assert ("D7", FindingKind.BROKEN_REFERENCE, FixAction.REPAIR_BROKEN_FORMULA) in locs
    assert all(f.location != "D9" for f in res.findings)


def test_formula_inconsistency_requires_manual_review_by_default(tmp_path: Path) -> None:
    p = tmp_path / "inconsistent.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Foglio1"
    ws.append(["A", "B", "C"])
    for r in range(2, 8):
        val_c = 999 if r == 4 else f"=A{r}+B{r}"
        ws.append([r, r * 2, val_c])
    wb.save(p)
    wb.close()

    res = analyze_workbook(p)
    f_c4 = [f for f in res.findings if f.location == "C4"]
    assert len(f_c4) == 1
    assert f_c4[0].kind == FindingKind.FORMULA_INCONSISTENCY
    assert f_c4[0].auto_fixable is False

    res_auto = analyze_workbook(p, rules=RulesConfig(fix_inconsistent_formulas=True))
    f_c4_auto = [f for f in res_auto.findings if f.location == "C4"]
    assert f_c4_auto[0].auto_fixable is True


def test_missing_sheet_reference_and_div0_detected(tmp_path: Path) -> None:
    p = tmp_path / "refs.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Main"
    ws["A1"] = "=FoglioFantasma!B2"
    ws["A2"] = "#DIV/0!"
    wb.save(p)
    wb.close()

    res = analyze_workbook(p)
    kinds = {f.kind for f in res.findings}
    assert FindingKind.BROKEN_REFERENCE in kinds
    assert FindingKind.FORMULA_ERROR in kinds


def test_configurable_data_validation(tmp_path: Path) -> None:
    rules_path = tmp_path / "rules.json"
    rules_path.write_text(
        """
        {
          "data_validations": [
            {
              "sheet": "Inv",
              "column": "A",
              "start_row": 2,
              "required": true,
              "trim_whitespace": true,
              "normalize_case": "upper"
            },
            {
              "sheet": "Inv",
              "column": "B",
              "start_row": 2,
              "value_type": "integer",
              "min": 0,
              "max": 100
            }
          ]
        }
        """,
        encoding="utf-8",
    )
    rules = load_rules(rules_path)

    p = tmp_path / "inv.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Inv"
    ws.append(["Codice", "Qta"])
    ws.append(["  ab-1 ", 50])
    ws.append(["AB-2", 150])  # > max
    wb.save(p)
    wb.close()

    res = analyze_workbook(p, rules=rules)
    auto = [f for f in res.findings if f.auto_fixable]
    manual = [f for f in res.findings if not f.auto_fixable]
    assert any(f.location == "A2" and f.expected_value == "AB-1" for f in auto)
    assert any(f.location == "B3" and f.kind == FindingKind.DATA_VALIDATION for f in manual)
