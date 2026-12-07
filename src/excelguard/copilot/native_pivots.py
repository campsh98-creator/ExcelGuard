"""Optional native PivotTable generation using Haris Musa's excel-mcp-server (MIT)."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from excelguard.copilot.models import OperationSpec


def create_native_pivots(
    path: Path, operations: list[OperationSpec], source_ranges: dict[str, str]
) -> list[str]:
    try:
        from excel_mcp.calc.engine import Engine
        from excel_mcp.config import Limits
        from excel_mcp.operations.pivot import PivotRequest, create_pivot
        from excel_mcp.operations.pivot_options import PivotValue
    except ImportError as exc:
        raise ImportError(
            "Installa l'extra excelguard[pivot] per usare le pivot senza Excel."
        ) from exc

    workbook = openpyxl.load_workbook(path)
    cached = openpyxl.load_workbook(path, data_only=True)
    names = []
    try:
        calculator = Engine(cached, workbook)

        def calculated_cells(sheet, area):
            return {
                cell.coordinate: calculator.calculate(sheet, cell.row, cell.column)
                for row in sheet[str(area)]
                for cell in row
                if cell.data_type == "f"
            }

        for op in operations:
            fields = op.params
            source, target = fields["source_sheet"], fields["target_sheet"]
            request = PivotRequest(
                rows=[fields["row_field"]],
                columns=[],
                values=[
                    PivotValue(field=fields["value_field"], function=fields.get("agg_func", "sum"))
                ],
                filters=[],
                fields=[],
                calculated=[],
                layout="tabular",
                subtotals=False,
                values_in="columns",
                name=fields.get("pivot_name", "CopilotPivot"),
            )
            create_pivot(
                workbook,
                workbook[source],
                source_ranges[source],
                workbook.create_sheet(target),
                "A1",
                request,
                Limits(),
                calculated_cells,
            )
            names.append(target)
        workbook.save(path)
    finally:
        workbook.close()
        cached.close()
    return names
