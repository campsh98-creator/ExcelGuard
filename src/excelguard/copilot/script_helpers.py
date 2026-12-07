"""Reusable Excel helper utilities exposed to sandboxed AI-generated Python scripts."""

from __future__ import annotations

import datetime as dt
import importlib.util
from collections.abc import Iterable, Mapping, Sequence
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from excelguard.copilot.models import OperationSpec, OperationType
from excelguard.copilot.native_pivots import create_native_pivots
from excelguard.copilot.profiler import (
    is_undefined_token,
    parse_date_value,
    profile_workbook,
    read_sheet_table,
)


def is_blank(val: Any) -> bool:
    """Return True for None or empty/whitespace-only strings."""
    return val is None or (isinstance(val, str) and not val.strip())


def same_text(a: Any, b: Any) -> bool:
    """Compare two values as trimmed case-insensitive text."""
    return (
        isinstance(a, str)
        and isinstance(b, str)
        and a.strip().casefold() == b.strip().casefold()
    )


def parse_date(val: Any) -> dt.date | None:
    """Parse Excel dates, ISO dates, DD/MM/YYYY, and Italian/English month strings."""
    return parse_date_value(val)


def to_number(val: Any) -> float | None:
    """Convert numbers and Italian/English numeric strings (e.g. '2,5') to float."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        cleaned = val.strip().replace("\u00a0", "").replace(" ", "")
        if not cleaned or is_undefined_token(cleaned):
            return None
        if "," in cleaned and "." in cleaned:
            if cleaned.rfind(",") > cleaned.rfind("."):
                cleaned = cleaned.replace(".", "").replace(",", ".")
            else:
                cleaned = cleaned.replace(",", "")
        elif "," in cleaned:
            cleaned = cleaned.replace(",", ".")
        try:
            return float(cleaned)
        except ValueError:
            return None
    return None


def read_table(
    path: str | Path,
    sheet_name: str | None = None,
    header_row: int | None = None,
) -> tuple[list[str], list[dict[str, Any]]]:
    """Read a worksheet into (headers_list, list_of_row_dicts)."""
    _sheet, _hdr_row, headers, rows = read_sheet_table(
        Path(path), sheet_name=sheet_name, header_row=header_row
    )
    return list(headers), rows


def format_sheet(
    ws: Worksheet,
    *,
    freeze_header: bool = True,
    auto_filter: bool = True,
    bold_last_row: bool = False,
    header_fill: str = "1E3A5F",
) -> None:
    """Apply clean corporate Excel formatting, freeze panes, auto-filter, and column widths."""
    max_row = ws.max_row or 0
    max_col = ws.max_column or 0
    if max_row < 1 or max_col < 1:
        return

    fill = PatternFill(start_color=header_fill, end_color=header_fill, fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D1D5DB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx in range(1, max_col + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = border

    for row_idx in range(2, max_row + 1):
        is_last = bold_last_row and row_idx == max_row
        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = border
            if is_last:
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

    for col_idx in range(1, max_col + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 8
        for row_idx in range(1, min(max_row + 1, 200)):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                text = str(val)
                if not text.startswith("="):
                    max_len = max(max_len, len(text))
        ws.column_dimensions[col_letter].width = min(max_len + 4, 48)

    if freeze_header:
        ws.freeze_panes = "A2"
    if auto_filter:
        last_col_letter = get_column_letter(max_col)
        ws.auto_filter.ref = f"A1:{last_col_letter}{max_row}"


def write_table(
    wb: openpyxl.Workbook,
    sheet_name: str,
    headers: Sequence[str],
    rows: Iterable[Mapping[str, Any] | Sequence[Any]],
    *,
    formatted: bool = True,
    auto_filter: bool = True,
    freeze_header: bool = True,
    bold_last_row: bool = False,
) -> Worksheet:
    """Create or replace a worksheet and write headers, rows, and formatting."""
    safe_title = sheet_name[:31]
    if safe_title in wb.sheetnames:
        del wb[safe_title]
    ws = wb.create_sheet(title=safe_title)
    hdr_list = list(headers)
    ws.append(hdr_list)
    for row in rows:
        if isinstance(row, Mapping):
            ws.append([row.get(col) for col in hdr_list])
        else:
            ws.append(list(row))
    if formatted:
        format_sheet(
            ws,
            freeze_header=freeze_header,
            auto_filter=auto_filter,
            bold_last_row=bold_last_row,
        )
    return ws


def add_chart(
    ws: Worksheet,
    chart_type: str,
    title: str,
    min_col: int,
    max_col: int,
    min_row: int,
    max_row: int,
    *,
    anchor: str = "E2",
    categories_col: int = 1,
) -> None:
    """Attach a BarChart, LineChart, or PieChart to a worksheet."""
    kind = chart_type.strip().lower()
    if kind == "line":
        chart: BarChart | LineChart | PieChart = LineChart()
    elif kind == "pie":
        chart = PieChart()
    else:
        chart = BarChart()
    chart.title = title
    data = Reference(ws, min_col=min_col, max_col=max_col, min_row=min_row, max_row=max_row)
    cats = Reference(
        ws, min_col=categories_col, min_row=min_row + 1, max_row=max_row
    )
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    ws.add_chart(chart, anchor)


def add_native_pivot(
    output_path: str | Path,
    source_sheet: str,
    target_sheet: str,
    pivot_name: str,
    row_field: str,
    value_field: str,
    agg_func: str = "sum",
) -> bool:
    """Create a native OOXML PivotTable via excel-mcp-server if installed."""
    if importlib.util.find_spec("excel_mcp") is None:
        return False
    out = Path(output_path)
    wb = openpyxl.load_workbook(out, read_only=True)
    try:
        ws = wb[source_sheet]
        max_row = ws.max_row or 1
        max_col = ws.max_column or 1
    finally:
        wb.close()
    last_col = get_column_letter(max_col)
    op = OperationSpec(
        op=OperationType.ADD_PIVOT,
        params={
            "source_sheet": source_sheet,
            "target_sheet": target_sheet,
            "pivot_name": pivot_name,
            "row_field": row_field,
            "value_field": value_field,
            "agg_func": agg_func,
        },
    )
    create_native_pivots(out, [op], {source_sheet: f"A1:{last_col}{max_row}"})
    return True


def inspect_workbook(path: str | Path) -> dict[str, Any]:
    """Return sheet names, headers, row counts, and inferred column types."""
    prof = profile_workbook(Path(path))
    return {
        "file": prof.path.name,
        "sheets": [
            {
                "name": s.name,
                "header_row": s.header_row,
                "row_count": s.row_count,
                "columns": [
                    {"name": c.name, "type": c.inferred_type, "years": list(c.years)}
                    for c in s.columns
                ],
            }
            for s in prof.sheets
        ],
    }
