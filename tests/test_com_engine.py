"""Real Microsoft Excel COM integration tests (Windows + Excel installed)."""

from __future__ import annotations

import gc
import subprocess
from pathlib import Path

import openpyxl
import pytest

from excelguard.com_driver import ExcelSession, is_excel_com_available
from excelguard.models import WorkbookStatus
from excelguard.ooxml_inspector import inspect_workbook_ooxml, sha256_file
from excelguard.pipeline import process_workbook
from excelguard.rules import load_rules

pytestmark = [
    pytest.mark.com,
    pytest.mark.skipif(not is_excel_com_available(), reason="Microsoft Excel COM non disponibile"),
]


def _count_excel_processes() -> int:
    res = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/NH"],
        capture_output=True,
        text=True,
        check=False,
    )
    return sum(1 for line in res.stdout.splitlines() if "EXCEL.EXE" in line.upper())


def test_com_formula_repair_recalc_and_idempotency(tmp_path: Path) -> None:
    src = tmp_path / "fatture.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Fatture"
    ws.append(["Item", "Qty", "Price", "Total"])
    for r in range(2, 9):
        if r == 5:
            formula = None
        elif r == 7:
            formula = "=#REF!*C7"
        else:
            formula = f"=B{r}*C{r}"
        ws.append([f"Item {r}", r, 10, formula])
    ws.append(["Totale", "=SUM(B2:B8)", None, "=SUM(D2:D8)"])
    wb.save(src)
    wb.close()

    orig_sha = sha256_file(src)
    out_dir = tmp_path / "out"
    rep = process_workbook(src, out_dir, use_com=True)

    assert sha256_file(src) == orig_sha
    assert rep.used_com is True
    assert rep.status == WorkbookStatus.VALIDATO, rep.validation.summary
    assert rep.output_path is not None

    # Verify independent OOXML inspection shows real recalculated numeric values!
    out_insp = inspect_workbook_ooxml(rep.output_path)
    assert out_insp.cells["Fatture"]["D5"].value == 50
    assert out_insp.cells["Fatture"]["D7"].value == 70
    assert out_insp.cells["Fatture"]["D9"].value == 350

    # Idempotency on repaired workbook -> GIA_CORRETTO byte-identical
    rep2 = process_workbook(rep.output_path, tmp_path / "out2", use_com=True)
    assert rep2.status == WorkbookStatus.GIA_CORRETTO
    assert rep2.output_sha256 == rep.output_sha256


def test_com_pivot_page_filter_source_expand_and_chart_preservation(tmp_path: Path) -> None:
    src = tmp_path / "sales_pivot.xlsx"
    rules_path = tmp_path / "rules.json"
    rules_path.write_text(
        """
        {
          "auto_expand_pivots": true,
          "refresh_pivots": true,
          "pivot_expectations": [
            {
              "pivot_name": "SalesPivot",
              "target_sheet": "Riepilogo",
              "expected_page_filters": {"Region": "North"},
              "auto_expand_source": true,
              "refresh": true
            }
          ]
        }
        """,
        encoding="utf-8",
    )
    rules = load_rules(rules_path)

    # Create workbook with PivotTable + Chart via COM
    wb = openpyxl.Workbook()
    ws_data = wb.active
    ws_data.title = "DatiVendite"
    ws_data.append(["Region", "Category", "Units", "Revenue"])
    for row in [
        ("North", "Hardware", 10, 1000),
        ("North", "Software", 15, 1500),
        ("South", "Hardware", 8, 800),
        ("South", "Services", 12, 1200),
        ("North", "Services", 6, 600),
        ("North", "Hardware", 11, 1100),  # Row 7 intentionally outside A1:D6
    ]:
        ws_data.append(list(row))
    wb.create_sheet("Riepilogo")
    wb.save(src)
    wb.close()

    with ExcelSession() as session:
        excel = session.app
        xl_wb = excel.Workbooks.Open(str(src.resolve()))
        try:
            ws_src = xl_wb.Worksheets("DatiVendite")
            ws_piv = xl_wb.Worksheets("Riepilogo")
            pc = xl_wb.PivotCaches().Create(SourceType=1, SourceData=ws_src.Range("A1:D6"))
            pt = pc.CreatePivotTable(TableDestination=ws_piv.Range("A3"), TableName="SalesPivot")
            pt.PivotFields("Region").Orientation = 3
            pt.PivotFields("Region").Position = 1
            pt.PivotFields("Category").Orientation = 1
            pt.PivotFields("Category").Position = 1
            pt.AddDataField(pt.PivotFields("Revenue"), "Sum of Revenue", -4157)
            pt.PivotFields("Region").CurrentPage = "South"
            pt.RefreshTable()

            chart_obj = ws_src.ChartObjects().Add(360, 20, 320, 200)
            chart_obj.Chart.ChartType = 51
            chart_obj.Chart.SetSourceData(ws_src.Range("B1:D6"))
            xl_wb.Save()
        finally:
            xl_wb.Close(SaveChanges=False)
            ws_src = ws_piv = pc = pt = chart_obj = xl_wb = None
            gc.collect()

    before_procs = _count_excel_processes()
    rep = process_workbook(src, tmp_path / "out", rules=rules, use_com=True)
    after_procs = _count_excel_processes()

    assert after_procs <= before_procs
    failed = [(c.name, c.detail) for c in rep.validation.checks if not c.passed]
    assert rep.status == WorkbookStatus.VALIDATO, f"{rep.validation.summary} | {failed}"
    assert rep.output_path is not None

    # Verify independently via pure OOXML parser
    out_insp = inspect_workbook_ooxml(rep.output_path)
    assert len(out_insp.chart_parts) == 1
    assert len(out_insp.pivots) == 1
    pt_insp = out_insp.pivots[0]
    assert pt_insp.source_ref.replace("$", "").upper() == "A1:D7"
    region_pf = next(f for f in pt_insp.page_fields if f.name == "Region")
    assert region_pf.selected_item == "North"
    assert not region_pf.multiple_items
