"""Tests for bilingual deterministic Copilot parser, plan validation, and security gates."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import openpyxl

from excelguard.copilot.models import AmbiguitySeverity, OperationType
from excelguard.copilot.parser import parse_instructions
from excelguard.copilot.profiler import profile_workbook


def _make_sample_workbook(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Aperture"
    ws.append(["Negozio", "Categoria", "Data_Apertura", "Quantita", "Moltiplicatore"])
    ws.append(["S1", "Nuova Apertura", dt.date(2025, 1, 10), 2, 3])
    ws.append(["S2", "Restyling", dt.date(2025, 2, 15), 4, 2])
    ws.append(["S3", "Chiusura", dt.date(2024, 11, 20), 5, 1])
    ws.append(["S4", "Nuova Apertura", "Da definire", 1, 3])
    wb.save(path)
    wb.close()
    return path


def test_parse_italian_instructions(tmp_path: Path) -> None:
    wb_path = _make_sample_workbook(tmp_path / "sample.xlsx")
    prof = profile_workbook(wb_path)

    instr = (
        "Filtra solo le categorie Nuova Apertura e Restyling, escludi il periodo 2024, "
        "includi le date non definite in un gruppo dedicato. "
        "Calcola le quantità con il moltiplicatore e crea un riepilogo mensile formattato "
        "con i record filtrati e un grafico a barre."
    )
    plan = parse_instructions(instr, [prof])
    assert plan.language == "it"
    assert not plan.has_blocking_ambiguities
    ops = [op.op for op in plan.operations]
    assert OperationType.FILTER_ROWS in ops
    assert OperationType.CALCULATE_COLUMN in ops
    assert OperationType.GROUP_AGGREGATE in ops
    assert OperationType.CREATE_SHEET in ops
    assert OperationType.ADD_CHART in ops

    grp = next(op for op in plan.operations if op.op == OperationType.GROUP_AGGREGATE)
    assert grp.params["granularity"] == "month"
    assert grp.params["undefined_group_label"] == "Date non definite"


def test_parse_english_instructions(tmp_path: Path) -> None:
    wb_path = _make_sample_workbook(tmp_path / "sample_en.xlsx")
    prof = profile_workbook(wb_path)

    instr = (
        "Filter only Nuova Apertura and Restyling, exclude 2024, "
        "include undefined dates in an undefined-date group. "
        "Compute calculated quantities using the multiplier, "
        "produce filtered records and a formatted monthly summary."
    )
    plan = parse_instructions(instr, [prof])
    assert plan.language == "en"
    assert not plan.has_blocking_ambiguities
    grp = next(op for op in plan.operations if op.op == OperationType.GROUP_AGGREGATE)
    assert grp.params["granularity"] == "month"
    assert grp.params["undefined_group_label"] == "Undefined Dates"


def test_surfaces_ambiguities_and_unsupported_requests(tmp_path: Path) -> None:
    wb_path = _make_sample_workbook(tmp_path / "amb.xlsx")
    prof = profile_workbook(wb_path)

    # Unknown column in SELECT_COLUMNS -> BLOCKING ambiguity
    plan_bad_col = parse_instructions(
        "Seleziona solo le colonne Negozio, ColonnaInesistente", [prof]
    )
    assert plan_bad_col.has_blocking_ambiguities
    assert any(a.severity == AmbiguitySeverity.BLOCKING for a in plan_bad_col.ambiguities)

    # Undefined dates warning when date filter omits undefined-date instruction
    plan_warn = parse_instructions("Escludi anno 2024 e fai riepilogo mensile", [prof])
    assert any(a.code == "UNDEFINED_DATES_POLICY" for a in plan_warn.ambiguities)

    # Unsupported requests surfaced cleanly
    plan_unsup = parse_instructions(
        "Filtra solo Nuova Apertura. Invia una email al manager e chiama API cloud.",
        [prof],
    )
    assert len(plan_unsup.unsupported_requests) >= 2


def test_rejects_unsafe_formula_code_injection(tmp_path: Path) -> None:
    wb_path = _make_sample_workbook(tmp_path / "sec.xlsx")
    prof = profile_workbook(wb_path)

    plan = parse_instructions(
        "Calcola Evil = __import__('os').system('calc')",
        [prof],
    )
    assert plan.has_blocking_ambiguities
    assert any(a.code == "UNSAFE_OR_INVALID_FORMULA" for a in plan.ambiguities)
