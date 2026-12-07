"""Generate 100% synthetic, generic example workbooks for ExcelGuard."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from excelguard.com_driver import ExcelSession, is_excel_com_available


def create_clean_budget(dest: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Budget"
    ws.append(["Categoria", "Q1", "Q2", "Totale"])
    rows = [
        ("Infrastruttura", 1200, 1350),
        ("Licenze", 450, 450),
        ("Formazione", 800, 600),
        ("Hardware", 1500, 900),
        ("Supporto", 700, 750),
    ]
    for idx, (cat, q1, q2) in enumerate(rows, start=2):
        ws.append([cat, q1, q2, f"=B{idx}+C{idx}"])
    ws.append(["Totale Generale", "=SUM(B2:B6)", "=SUM(C2:C6)", "=SUM(D2:D6)"])
    wb.save(dest)
    wb.close()


def create_invoices_missing_formula(dest: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Fatture"
    ws.append(["Articolo", "Quantita", "PrezzoUnitario", "TotaleRiga"])
    items = [
        ("Articolo A", 2, 50.0),
        ("Articolo B", 5, 20.0),
        ("Articolo C", 3, 35.0),
        ("Articolo D", 4, 15.0),  # row 5 -> missing formula intentionally
        ("Articolo E", 1, 120.0),
        ("Articolo F", 6, 10.0),  # row 7 -> #REF! formula intentionally
        ("Articolo G", 2, 45.0),
    ]
    for idx, (name, qty, price) in enumerate(items, start=2):
        if idx == 5:
            formula = None
        elif idx == 7:
            formula = "=#REF!*C7"
        else:
            formula = f"=B{idx}*C{idx}"
        ws.append([name, qty, price, formula])
    ws.append(["Totale", "=SUM(B2:B8)", None, "=SUM(D2:D8)"])
    wb.save(dest)
    wb.close()


def create_inventory_validation(dest: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Inventario"
    ws.append(["Codice", "Descrizione", "Giacenza"])
    ws.append(["  sku-001 ", "Sensore Termico", 120])
    ws.append(["sku-002", "Cavo Rete", 45])
    ws.append(["SKU-003", "Alimentatore", -5])  # Out of range -> requires manual review
    ws.append(["SKU-004", "Switch 8 Porte", 18])
    wb.save(dest)
    wb.close()


def create_sales_pivot_and_chart_com(dest: Path) -> bool:
    """Create a real Excel workbook with PivotTable + Chart via Excel COM."""
    if not is_excel_com_available():
        return False

    # Base workbook with raw data
    wb = openpyxl.Workbook()
    ws_data = wb.active
    ws_data.title = "DatiVendite"
    ws_data.append(["Region", "Category", "Units", "Revenue"])
    data_rows = [
        ("North", "Hardware", 10, 1000),
        ("North", "Software", 15, 1500),
        ("South", "Hardware", 8, 800),
        ("South", "Services", 12, 1200),
        ("North", "Services", 6, 600),
        ("South", "Software", 9, 900),
        ("North", "Hardware", 11, 1100),  # row 8 -> intentionally outside initial A1:D7 range!
    ]
    for r in data_rows:
        ws_data.append(list(r))
    wb.create_sheet("Riepilogo")
    wb.save(dest)
    wb.close()

    with ExcelSession() as session:
        excel = session.app
        xl_wb = excel.Workbooks.Open(str(dest.resolve()))
        try:
            ws_src = xl_wb.Worksheets("DatiVendite")
            ws_piv = xl_wb.Worksheets("Riepilogo")

            # Pivot source intentionally stops at row 7 (missing row 8)
            pc = xl_wb.PivotCaches().Create(SourceType=1, SourceData=ws_src.Range("A1:D7"))
            pt = pc.CreatePivotTable(
                TableDestination=ws_piv.Range("A3"),
                TableName="SalesPivot",
            )
            pt.PivotFields("Region").Orientation = 3  # xlPageField
            pt.PivotFields("Region").Position = 1
            pt.PivotFields("Category").Orientation = 1  # xlRowField
            pt.PivotFields("Category").Position = 1
            pt.AddDataField(pt.PivotFields("Revenue"), "Sum of Revenue", -4157)  # xlSum

            # Intentionally set wrong page filter ("South" instead of expected "North")
            pt.PivotFields("Region").CurrentPage = "South"
            pt.RefreshTable()

            # Add an embedded chart on DatiVendite (same sheet as source range)
            chart_obj = ws_src.ChartObjects().Add(360, 20, 340, 220)
            chart_obj.Chart.ChartType = 51  # xlColumnClustered
            chart_obj.Chart.SetSourceData(ws_src.Range("B1:D7"))
            chart_obj.Chart.HasTitle = True
            chart_obj.Chart.ChartTitle.Text = "Vendite per Categoria"

            xl_wb.Save()
        finally:
            xl_wb.Close(SaveChanges=False)
    return True


def generate_all(output_dir: Path | None = None) -> list[Path]:
    target = output_dir or (Path(__file__).resolve().parent / "workbooks")
    target.mkdir(parents=True, exist_ok=True)
    created: list[Path] = []

    p1 = target / "01_budget_pulito.xlsx"
    create_clean_budget(p1)
    created.append(p1)

    p2 = target / "02_fatture_formula_mancante.xlsx"
    create_invoices_missing_formula(p2)
    created.append(p2)

    p3 = target / "03_inventario_validazione.xlsx"
    create_inventory_validation(p3)
    created.append(p3)

    p4 = target / "04_vendite_con_pivot_e_grafico.xlsx"
    if create_sales_pivot_and_chart_com(p4):
        created.append(p4)

    return created


if __name__ == "__main__":
    paths = generate_all()
    for p in paths:
        print(f"GENERATED: {p}")
