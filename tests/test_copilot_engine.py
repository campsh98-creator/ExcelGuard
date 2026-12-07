"""Comprehensive tests for Copilot execution engine, validator, workflows, and offline guarantee."""

from __future__ import annotations

import datetime as dt
import socket
from pathlib import Path

import openpyxl

from excelguard.copilot.engine import execute_copilot_plan
from excelguard.copilot.parser import parse_instructions
from excelguard.copilot.profiler import profile_workbook
from excelguard.copilot.workflows import (
    list_workflows,
    load_workflow,
    rebind_workflow_to_workbooks,
    save_workflow,
)
from excelguard.models import WorkbookStatus
from excelguard.ooxml_inspector import sha256_file


def _create_operations_workbook(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Dati"
    ws.append(["Negozio", "Categoria", "Data", "Quantita", "Moltiplicatore", "Importo"])
    ws.append(["  roma 1 ", "Nuova Apertura", dt.date(2025, 1, 5), 2, 3, 100.0])
    ws.append(["  roma 1 ", "Nuova Apertura", dt.date(2025, 1, 5), 2, 3, 100.0])  # duplicate
    ws.append(["milano 2", "Restyling", dt.date(2025, 2, 12), 4, 2, 200.0])
    ws.append(["napoli 3", "Chiusura", dt.date(2024, 10, 1), 3, 1, 50.0])
    ws.append(["torino 4", "Nuova Apertura", "TBD", 1, 3, 75.0])
    wb.save(path)
    wb.close()
    return path


def test_engine_clean_dedup_calc_sort_yearly_chart_and_workflow(tmp_path: Path) -> None:
    src = _create_operations_workbook(tmp_path / "ops.xlsx")
    orig_sha = sha256_file(src)
    prof = profile_workbook(src)

    instr = (
        "Pulisci gli spazi superflui, rimuovi duplicati su Negozio e Data, "
        "escludi Chiusura, escludi anno 2024, includi date non definite. "
        "Calcola Totale_Pesato = Importo * Moltiplicatore. "
        "Ordina per Negozio crescente. "
        "Crea riepilogo annuale formattato con grafico a barre."
    )
    plan = parse_instructions(instr, [prof])
    assert not plan.has_blocking_ambiguities

    out_dir = tmp_path / "out"
    res = execute_copilot_plan(plan, out_dir, use_com=False)
    assert res.output_path is not None and res.output_path.exists()
    assert res.validation.status == WorkbookStatus.VALIDATO
    assert sha256_file(src) == orig_sha
    assert res.filtered_row_count == 3  # roma 1 (deduped), milano 2, torino 4
    assert "Riepilogo_Annuale" in res.sheets_created

    # Verify independent readback + chart presence
    wb_out = openpyxl.load_workbook(res.output_path, data_only=True)
    try:
        ws_sum = wb_out["Riepilogo_Annuale"]
        rows = list(ws_sum.iter_rows(values_only=True))
        # Header, 2025, Date non definite, Totale
        assert rows[1][0] == "2025"
        assert rows[1][1] == 2  # roma 1 + milano 2
        assert rows[2][0] == "Date non definite"
        assert rows[2][1] == 1  # torino 4
        assert len(ws_sum._charts) == 1
    finally:
        wb_out.close()

    # Save workflow, load, rebind to same workbook, re-execute
    wf_dir = tmp_path / "workflows"
    wf_path = save_workflow(plan, "Annual Summary Workflow", wf_dir, "Test reusable workflow")
    metas = list_workflows(wf_dir)
    assert len(metas) == 1
    loaded_wf = load_workflow(wf_path)
    rebound = rebind_workflow_to_workbooks(loaded_wf, [prof])
    res2 = execute_copilot_plan(rebound, out_dir, use_com=False)
    assert res2.validation.status == WorkbookStatus.VALIDATO
    assert res2.output_path is not None and res2.output_path.name.endswith("_v1.xlsx")


def test_engine_transform_existing_mode_preserves_original_sheets(tmp_path: Path) -> None:
    src = _create_operations_workbook(tmp_path / "existing.xlsx")
    orig_sha = sha256_file(src)
    prof = profile_workbook(src)

    plan = parse_instructions(
        "Trasforma il workbook esistente: filtra solo Nuova Apertura, "
        "includi date non definite e fai riepilogo mensile.",
        [prof],
    )
    assert plan.mode == "transform_existing"
    res = execute_copilot_plan(plan, tmp_path / "out_tr", use_com=False)
    assert res.validation.status == WorkbookStatus.VALIDATO
    assert sha256_file(src) == orig_sha

    wb_out = openpyxl.load_workbook(res.output_path, data_only=True)
    try:
        assert "Dati" in wb_out.sheetnames
        assert "Riepilogo_Mensile" in wb_out.sheetnames
    finally:
        wb_out.close()


def test_engine_merge_and_reconcile_two_workbooks(tmp_path: Path) -> None:
    wb1_p = tmp_path / "left.xlsx"
    wb1 = openpyxl.Workbook()
    ws1 = wb1.active
    ws1.title = "F1"
    ws1.append(["Codice", "Importo"])
    ws1.append(["A01", 100])
    ws1.append(["A02", 200])
    ws1.append(["A03", 300])
    wb1.save(wb1_p)
    wb1.close()

    wb2_p = tmp_path / "right.xlsx"
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.title = "F2"
    ws2.append(["Codice", "Importo"])
    ws2.append(["A01", 100])
    ws2.append(["A02", 250])
    ws2.append(["A04", 400])
    wb2.save(wb2_p)
    wb2.close()

    profs = [profile_workbook(wb1_p), profile_workbook(wb2_p)]
    plan_rec = parse_instructions("Riconcilia i due workbook su Codice", profs)
    res_rec = execute_copilot_plan(plan_rec, tmp_path / "rec_out", use_com=False)
    assert res_rec.validation.status == WorkbookStatus.VALIDATO
    statuses = {r[0]: r[1] for r in res_rec.summary_rows}
    assert statuses == {
        "A01": "MATCH",
        "A02": "DIFF",
        "A03": "SOLO_FILE_1",
        "A04": "SOLO_FILE_2",
    }

    plan_app = parse_instructions(
        "Unisci i due workbook e seleziona colonne Codice, Importo", profs
    )
    res_app = execute_copilot_plan(plan_app, tmp_path / "app_out", use_com=False)
    assert res_app.validation.status == WorkbookStatus.VALIDATO
    assert res_app.filtered_row_count == 6


def test_copilot_offline_no_network_calls(tmp_path: Path, monkeypatch) -> None:
    def fail_connect(*_args, **_kwargs):
        raise AssertionError("Copilot must not open any network connection in offline mode!")

    monkeypatch.setattr(socket, "create_connection", fail_connect)

    src = _create_operations_workbook(tmp_path / "offline.xlsx")
    prof = profile_workbook(src)
    plan = parse_instructions(
        "Filtra solo Nuova Apertura, includi date non definite e crea riepilogo mensile.",
        [prof],
    )
    res = execute_copilot_plan(plan, tmp_path / "out_off", use_com=False)
    assert res.validation.status == WorkbookStatus.VALIDATO
