"""Microsoft Excel COM integration test for ExcelGuard Copilot (Windows + Excel)."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import openpyxl
import pytest

from excelguard.com_driver import is_excel_com_available
from excelguard.copilot.engine import execute_copilot_plan
from excelguard.copilot.parser import parse_instructions
from excelguard.copilot.profiler import profile_workbook
from excelguard.models import WorkbookStatus
from excelguard.ooxml_inspector import inspect_workbook_ooxml


@pytest.mark.com
def test_copilot_com_formula_recalculation_and_pivot(tmp_path: Path) -> None:
    if not is_excel_com_available():
        pytest.skip("Microsoft Excel COM non disponibile.")

    src = tmp_path / "com_copilot.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Vendite"
    ws.append(["Negozio", "Categoria", "Data", "Quantita", "Moltiplicatore"])
    ws.append(["S1", "Nuova Apertura", dt.date(2025, 1, 10), 2, 3])
    ws.append(["S2", "Restyling", dt.date(2025, 2, 12), 4, 2])
    ws.append(["S3", "Nuova Apertura", "Da definire", 1, 3])
    wb.save(src)
    wb.close()

    prof = profile_workbook(src)
    plan = parse_instructions(
        "Filtra solo Nuova Apertura e Restyling, includi date non definite, "
        "calcola le quantità con il moltiplicatore, crea riepilogo mensile formattato "
        "e crea una tabella pivot.",
        [prof],
    )
    res = execute_copilot_plan(plan, tmp_path / "out_com", use_com=True)
    assert res.used_com is True
    assert res.validation.status == WorkbookStatus.VALIDATO
    assert res.output_path is not None

    insp = inspect_workbook_ooxml(res.output_path)
    assert len(insp.pivots) >= 1

    # Verify Excel COM cached recalculated formula values on disk
    wb_v = openpyxl.load_workbook(res.output_path, data_only=True)
    try:
        ws_sum = wb_v["Riepilogo_Mensile"]
        # Row 5 is Totale row: =SUM(B2:B4)=3, =SUM(C2:C4)=17
        assert ws_sum["B5"].value == 3
        assert ws_sum["C5"].value == 17
    finally:
        wb_v.close()
