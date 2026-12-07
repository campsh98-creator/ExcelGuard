"""Synthetic Tkinter and workbook acceptance tests for ExcelGuard v0.3."""

from __future__ import annotations

import datetime as dt
import os
import time
import tkinter as tk
from dataclasses import replace
from pathlib import Path

import openpyxl
import pytest

from excelguard.copilot.engine import execute_copilot_plan
from excelguard.copilot.models import OperationType
from excelguard.copilot.parser import parse_instructions
from excelguard.copilot.profiler import profile_workbook
from excelguard.gui import ExcelGuardApp
from excelguard.models import WorkbookStatus
from excelguard.ooxml_inspector import sha256_file

REQUEST = (
    "Filtra solo le categorie Ricambio e Servizio. Mantieni le date dell'anno civile 2026. "
    'Includi le date non definite "RINVIO" e "IN ATTESA" in un gruppo dedicato. '
    "Escludi le date vuote e tutti gli altri anni. "
    "Calcola Quantita_Calcolata = Quantita * 2.5. "
    "Crea due fogli formattati con i record filtrati e un riepilogo mensile "
    "con tutti i 12 mesi, inclusi quelli con zero record, e totali con formule Excel."
)
SOURCE_ROWS = (
    ("O1", "Ricambio", dt.datetime(2026, 1, 3), 2),
    ("O2", "Servizio", dt.datetime(2026, 1, 20), 4),
    ("O3", "Servizio", dt.datetime(2026, 4, 9), 3),
    ("O4", "Ricambio", dt.datetime(2026, 12, 31), 10),
    ("O5", "Ricambio", "RINVIO", 8),
    ("O6", "Servizio", "IN ATTESA", 5),
    ("O7", "Ricambio", None, 100),
    ("O8", "Ricambio", dt.datetime(2025, 6, 12), 200),
    ("O9", "Servizio", dt.datetime(2027, 1, 1), 300),
    ("O10", "Altro", dt.datetime(2026, 1, 10), 400),
    ("O11", "Altro", "RINVIO", 500),
    ("O12", "Servizio", "TBD", 600),
    ("O13", "Ricambio", "data errata", 700),
)


def _workbook(path: Path) -> Path:
    workbook = openpyxl.Workbook()
    workbook.active.title = "Archivio"
    workbook["Archivio"].append(("Codice", "Volume"))
    for number in range(217):
        workbook["Archivio"].append((f"A{number}", number))
    source = workbook.create_sheet("Movimenti")
    source.append(("Movimenti di prova",))
    source.append(("Generati localmente",))
    source.append(())
    source.append(("Ordine", "Categoria", "Data", "Quantita"))
    for row in SOURCE_ROWS:
        source.append(row)
    notes = workbook.create_sheet("Note")
    notes.append(("Nota",))
    notes.append(("Set sintetico",))
    workbook.save(path)
    workbook.close()
    return path


def _check_calendar_output(path: Path) -> None:
    formulas = openpyxl.load_workbook(path)
    values = openpyxl.load_workbook(path, data_only=True)
    try:
        assert formulas.sheetnames == ["Record_Filtrati", "Riepilogo_Mensile"]
        for sheet in formulas:
            assert sheet.freeze_panes == "A2"
            assert all(cell.font.bold for cell in sheet[1])
            assert sheet.auto_filter.ref
        detail = formulas["Record_Filtrati"]
        assert tuple(c.value for c in detail[1]) == (
            "Ordine",
            "Categoria",
            "Data",
            "Quantita",
            "Quantita_Calcolata",
        )
        expected_detail = (
            (*SOURCE_ROWS[0], 5),
            (*SOURCE_ROWS[1], 10),
            (*SOURCE_ROWS[2], 7.5),
            (*SOURCE_ROWS[3], 25),
            (*SOURCE_ROWS[4], 20),
            (*SOURCE_ROWS[5], 12.5),
        )
        assert tuple(values["Record_Filtrati"].values)[1:] == expected_detail
        assert [detail[f"E{row}"].value.replace(" ", "") for row in range(2, 8)] == [
            f"=D{row}*2.5" for row in range(2, 8)
        ]
        summary = formulas["Riepilogo_Mensile"]
        assert tuple(values[summary.title].values) == (
            ("Mese", "Conteggio", "Quantita_Calcolata", "Quantita_Base"),
            ("2026-01", 2, 15, 6),
            ("2026-02", 0, 0, 0),
            ("2026-03", 0, 0, 0),
            ("2026-04", 1, 7.5, 3),
            ("2026-05", 0, 0, 0),
            ("2026-06", 0, 0, 0),
            ("2026-07", 0, 0, 0),
            ("2026-08", 0, 0, 0),
            ("2026-09", 0, 0, 0),
            ("2026-10", 0, 0, 0),
            ("2026-11", 0, 0, 0),
            ("2026-12", 1, 25, 10),
            ("Date non definite", 2, 32.5, 13),
            ("Totale", 6, 80, 32),
        )
        assert [cell.value for cell in summary[15]] == [
            "Totale",
            "=SUM(B2:B14)",
            "=SUM(C2:C14)",
            "=SUM(D2:D14)",
        ]
        assert summary["A14"].fill.start_color.rgb.endswith("FEF3C7")
    finally:
        formulas.close()
        values.close()


def _wait_for_gui(root: tk.Tk, app: ExcelGuardApp, timeout: float) -> None:
    deadline = time.monotonic() + timeout
    while app.copilot.is_busy and time.monotonic() < deadline:
        root.update()
        time.sleep(0.03)
    root.update()
    assert not app.copilot.is_busy, app.copilot.status_var.get()


@pytest.mark.gui
@pytest.mark.parametrize(
    "model", ["", "gpt-oss:20b", "qwen3-coder:30b"], ids=["deterministic", "gpt-oss", "qwen"]
)
def test_calendar_through_desktop_gui(tmp_path: Path, model: str) -> None:
    if model and os.getenv("EXCELGUARD_TEST_OLLAMA") != "1":
        pytest.skip("Set EXCELGUARD_TEST_OLLAMA=1 to run live local inference")
    source = _workbook(tmp_path / "synthetic_calendar.xlsx")
    original_digest = sha256_file(source)
    root = tk.Tk()
    try:
        app = ExcelGuardApp(root)
        ui = app.copilot
        ui.parent.master.select(ui.parent)
        ui.set_workbooks([source])
        ui.set_output_dir(tmp_path / "results")
        ui.instruction_text.insert("1.0", REQUEST)
        if model:
            ui.use_local_llm_var.set(True)
            ui.legacy_llm_var.set(True)
            ui.combo_model.current(0 if model == "gpt-oss:20b" else 1)
        root.update()
        ui.btn_preview.invoke()
        _wait_for_gui(root, app, 650 if model else 10)
        plan = ui.current_plan
        assert plan is not None, ui.status_var.get()
        print(f"planner={plan.interpretation_source} warnings={plan.warnings}")
        assert not plan.has_blocking_ambiguities, plan.to_dict()
        assert plan.source_tables[0][:2] == ("Movimenti", 4)
        assert plan.interpretation_source == (f"local_llm:{model}" if model else "deterministic")
        if model:
            assert any("token generati" in message for message in plan.warnings)
        ui.btn_execute.invoke()
        _wait_for_gui(root, app, 380 if model else 60)
        result = ui.last_result
        assert result is not None, ui.status_var.get()
        print(
            f"execution={result.elapsed_seconds:.2f}s com={result.used_com} "
            f"warnings={result.warnings}"
        )
        assert result.validation.status is WorkbookStatus.VALIDATO, result
        assert ui.kpi_vars["validation"].get() == "VALIDATO"
        assert result.filtered_row_count == 6 and len(result.summary_rows) == 13
        assert result.output_path is not None and result.used_com
        _check_calendar_output(result.output_path)
        assert sha256_file(source) == original_digest
        ui.instruction_text.insert(tk.END, "\nTrasponi il riepilogo.")
        root.update()
        assert ui.current_plan is None
        assert ui.kpi_vars["validation"].get() == "—"
    finally:
        root.destroy()


def test_incomplete_or_stale_plan_is_blocked(tmp_path: Path) -> None:
    source = _workbook(tmp_path / "calendar.xlsx")
    plan = parse_instructions(REQUEST, [profile_workbook(source)])
    assert not plan.has_blocking_ambiguities, plan.to_dict()
    detail = next(op for op in plan.operations if op.op is OperationType.CREATE_SHEET)
    incomplete = execute_copilot_plan(
        replace(plan, operations=(detail,)), tmp_path / "bad", use_com=False
    )
    assert incomplete.output_path is None
    assert incomplete.validation.status is WorkbookStatus.REVISIONE_MANUALE
    assert (
        "Filtro" in incomplete.validation.summary or "FILTER_ROWS" in incomplete.validation.summary
    )

    forged = []
    for op in plan.operations:
        if op.op is OperationType.FILTER_ROWS:
            rules = [dict(rule) for rule in op.params["rules"]]
            category = next(rule for rule in rules if rule["kind"] == "category_include")
            category["values"] = ["Ricambio"]
            op = replace(op, params={"rules": rules})
        forged.append(op)
    assert (
        execute_copilot_plan(
            replace(plan, operations=tuple(forged)), tmp_path / "wrong-value", use_com=False
        ).output_path
        is None
    )

    modified = openpyxl.load_workbook(source)
    modified["Movimenti"]["D5"] = 99
    modified.save(source)
    modified.close()
    result = execute_copilot_plan(plan, tmp_path / "stale", use_com=False)
    assert result.output_path is None
    assert "cambiato" in result.validation.summary


def _table(path: Path, header: tuple, rows: list[tuple], *, title: str = "Data") -> Path:
    workbook = openpyxl.Workbook()
    workbook.active.title = title
    workbook.active.append(header)
    for row in rows:
        workbook.active.append(row)
    workbook.save(path)
    workbook.close()
    return path


def test_numeric_filter_sort_and_formula(tmp_path: Path) -> None:
    source = _table(
        tmp_path / "sensors.xlsx",
        ("Sensor", "Temperature"),
        [("T3", 18), ("T1", 25), ("T4", 31), ("T2", 28)],
    )
    plan = parse_instructions(
        "Filter Temperature >= 25. Calculate Heat_Index = Temperature * 1.25. "
        "Sort by Temperature descending. Create a formatted sheet.",
        [profile_workbook(source)],
    )
    assert not plan.has_blocking_ambiguities, plan.to_dict()
    result = execute_copilot_plan(plan, tmp_path / "out", use_com=False)
    assert result.validation.status is WorkbookStatus.VALIDATO, result
    assert result.output_path
    workbook = openpyxl.load_workbook(result.output_path)
    try:
        assert tuple(workbook.active.values) == (
            ("Sensor", "Temperature", "Heat_Index"),
            ("T4", 31, "=B2 * 1.25"),
            ("T2", 28, "=B3 * 1.25"),
            ("T1", 25, "=B4 * 1.25"),
        )
    finally:
        workbook.close()


def test_group_unrelated_columns_and_chart(tmp_path: Path) -> None:
    source = _table(
        tmp_path / "teams.xlsx",
        ("Team", "Hours", "Score"),
        [("North", 5, 80), ("South", 2, 96), ("North", 10, 70)],
    )
    plan = parse_instructions(
        "Group by Team. Sum Hours. Average Score. Create a formatted sheet and a bar chart.",
        [profile_workbook(source)],
    )
    assert not plan.has_blocking_ambiguities, plan.to_dict()
    result = execute_copilot_plan(plan, tmp_path / "out", use_com=False)
    assert result.validation.status is WorkbookStatus.VALIDATO, result
    assert result.summary_rows == (("North", 2, 15, 75), ("South", 1, 2, 96))
    assert result.output_path
    workbook = openpyxl.load_workbook(result.output_path)
    try:
        assert len(workbook.active._charts) == 1
        assert workbook.active["C4"].value == "=SUM(C2:C3)"
        assert workbook.active["D4"].value is None
    finally:
        workbook.close()


def test_left_join_manual_sheet_and_duplicate_keys(tmp_path: Path) -> None:
    left = _table(tmp_path / "assets.xlsx", ("Code", "Power"), [("P1", 3), ("P2", 8)])
    wb = openpyxl.load_workbook(left)
    duplicate_sheet = wb.create_sheet("Archived")
    duplicate_sheet.append(("Code", "Power"))
    duplicate_sheet.append(("P9", 100))
    wb.save(left)
    wb.close()
    right = _table(tmp_path / "tags.xlsx", ("Code", "Label"), [("P2", "Active"), ("P3", "New")])
    profiles = [profile_workbook(left), profile_workbook(right)]
    plan = parse_instructions("Left join on Code.", profiles)
    assert any(item.code == "AMBIGUOUS_SOURCE_SHEET" for item in plan.ambiguities)
    profiles[0] = replace(profiles[0], selected_sheet="Data")
    plan = parse_instructions("Left join on Code.", profiles)
    result = execute_copilot_plan(plan, tmp_path / "out", use_com=False)
    assert result.validation.status is WorkbookStatus.VALIDATO, result
    assert result.summary_rows == (("P1", 3, None), ("P2", 8, "Active"))

    _table(right, ("Code", "Label"), [("P2", "Active"), ("P2", "Duplicate")])
    plan = parse_instructions("Left join on Code.", [profiles[0], profile_workbook(right)])
    rejected = execute_copilot_plan(plan, tmp_path / "bad", use_com=False)
    assert rejected.output_path is None
    assert "duplicata" in rejected.validation.summary


def test_optional_native_pivot_without_excel_com(tmp_path: Path) -> None:
    pytest.importorskip("excel_mcp")
    source = _table(
        tmp_path / "dispatch.xlsx", ("Region", "Quantity"), [("East", 2), ("West", 7), ("East", 5)]
    )
    plan = parse_instructions("Create a pivot table.", [profile_workbook(source)])
    result = execute_copilot_plan(plan, tmp_path / "out", use_com=False)
    assert result.validation.status is WorkbookStatus.VALIDATO, result
    assert not result.used_com and result.output_path
    workbook = openpyxl.load_workbook(result.output_path)
    try:
        pivot_sheet = workbook["Pivot_Copilot"]
        assert len(pivot_sheet._pivots) == 1
        assert pivot_sheet._pivots[0].cache.recordCount == 3
        assert tuple(pivot_sheet.values)[1:] == (("East", 7), ("West", 7), ("Grand Total", 14))
    finally:
        workbook.close()


@pytest.mark.gui
def test_live_ollama_interprets_an_unparsed_filter(tmp_path: Path) -> None:
    if os.getenv("EXCELGUARD_TEST_OLLAMA") != "1":
        pytest.skip("Set EXCELGUARD_TEST_OLLAMA=1 to run live local inference")
    source = _table(
        tmp_path / "readings.xlsx", ("Sample", "Magnitude"), [("S1", 1), ("S2", 10), ("S3", 12)]
    )
    instruction = "Filter samples where Magnitude is no less than 10. Create a formatted sheet."
    assert parse_instructions(instruction, [profile_workbook(source)]).has_blocking_ambiguities
    root = tk.Tk()
    try:
        app = ExcelGuardApp(root)
        ui = app.copilot
        app.workspace_notebook.select(app.tab_copilot_ws)
        ui.set_workbooks([source])
        ui.set_output_dir(tmp_path / "results")
        ui.instruction_text.insert("1.0", instruction)
        ui.use_local_llm_var.set(True)
        ui.combo_model.current(1)
        root.update()
        ui.btn_preview.invoke()
        _wait_for_gui(root, app, 650)
        plan = ui.current_plan
        assert plan is not None, ui.status_var.get()
        print(f"freeform planner={plan.interpretation_source} warnings={plan.warnings}")
        if plan.ambiguities:
            print(f"freeform ambiguities={plan.ambiguities}")
        assert not plan.has_blocking_ambiguities, plan.to_dict()
        ui.btn_execute.invoke()
        _wait_for_gui(root, app, 60)
        result = ui.last_result
        assert result and result.output_path and result.validation.status is WorkbookStatus.VALIDATO
        workbook = openpyxl.load_workbook(result.output_path)
        try:
            assert tuple(workbook.active.values) == (
                ("Sample", "Magnitude"),
                ("S2", 10),
                ("S3", 12),
            )
        finally:
            workbook.close()
    finally:
        root.destroy()
