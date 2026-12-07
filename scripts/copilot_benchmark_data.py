"""Synthetic cases and an independent output oracle for the Copilot benchmark."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook

TASKS = {
    "calendar": (
        "From the authoritative event register, retain Launch and Retrofit only. Use 2027 "
        "dates and keep unscheduled records (blank or 'Unscheduled'); exclude other years and "
        "invalid date text. Put all original columns of those records in Records, in source "
        "order. Make a formatted Monthly sheet with counts for each of the twelve months "
        "of 2027, including zero-count months, followed by an Unscheduled group. Multiply "
        "only the grand total count, including Unscheduled, by 2.5. Leave every monthly and "
        "unscheduled count unchanged. Use columns Month and Count, and labels YYYY-MM and "
        "Grand Total."
    ),
    "inventory": (
        "From Stock Ledger, find active items with fewer than 8 units and put SKU, Units and "
        "Unit Price in a sheet named Reorder. Also include a Value column equal to Units "
        "times Unit Price, and put the items with the fewest units first. No totals."
    ),
    "quality": (
        "Use Quality Log. For each Team, show how many rows it has and the mean of its "
        "nonblank Score values. Save as a sheet named Quality, with columns Team, Samples, "
        "and Mean Score, ordered by team name. No grand total."
    ),
    "heldout_calendar": (
        "Use source sheet Scheduling Ledger. Filter Segment to Amber or Cobalt and Channel "
        "to Desk only. Keep dates in calendar year 2029 or the literal Waiting Review. "
        "Exclude blank dates, other years and invalid date text. Create formatted detail "
        "sheet Verified Records with all source columns in original order. Create formatted "
        "summary sheet Month Ledger with columns Month and Count, one row per month of 2029 "
        "in order using YYYY-MM, including zero counts. Add a Waiting Review group after "
        "December. Append Grand Total and multiply only the count on that row by 3. "
        "Use a live Excel formula for the grand total."
    ),
    "heldout_inventory": (
        "Use sheet Regional Inventory. Filter Route to Iris or Pine and keep only rows "
        "where Quantity is at least 3 and Quantity is below 9. Create a formatted sheet "
        "named Selected Items with columns Batch, Quantity and Extended Cost. Calculate "
        "Extended Cost as Quantity times Base Cost. Order by Quantity ascending. No totals."
    ),
}

EVENTS = [
    ("E-01", "Launch", datetime(2027, 1, 5), "north"),
    ("E-02", "Retrofit", "19/01/2027", None),
    ("E-03", "Launch", "2027-03-16", "south"),
    ("E-04", "Retired", datetime(2027, 3, 5), None),
    ("E-05", "Retrofit", None, "north"),
    ("E-06", "Launch", "Unscheduled", None),
    ("E-07", "Launch", "corrupt", "west"),
    ("E-08", "Retrofit", datetime(2026, 12, 31), "west"),
    ("E-09", "Retrofit", "2027-12-03", None),
    ("E-10", None, "2027-06-02", None),
    ("E-11", "Retired", None, None),
    ("E-12", "Launch", datetime(2028, 1, 1), None),
    ("E-13", "Launch", "02/04/2027", "east"),
]
EVENT_HEADERS = ("Event ID", "Class", "Planned Date", "Zone")
STOCK_HEADERS = ("SKU", "Units", "Unit Price", "State")
STOCK = [
    ("S-01", 7, 2.5, "Active"),
    ("S-02", 2, 4, "Active"),
    ("S-03", 1, 6, "Archived"),
    ("S-04", 8, 3, "Active"),
    ("S-05", 4, 1.25, "Active"),
    ("S-06", None, 2, "Active"),
]
QUALITY_HEADERS = ("Team", "Score", "Ticket")
QUALITY = [
    ("Cedar", 10, "Q-1"),
    ("Alder", None, "Q-2"),
    ("Alder", 4, "Q-3"),
    ("Cedar", 14, "Q-4"),
    ("Beech", 7, "Q-5"),
    ("Alder", 8, "Q-6"),
]
SCHEDULE_HEADERS = ("Ticket Code", "Segment", "Channel", "Due Date", "Internal Note")
SCHEDULE = [
    ("A001", "Amber", "Desk", datetime(2029, 1, 3), "CONFIDENTIAL-TREE-816"),
    ("A002", "Cobalt", "Desk", "19/01/2029", "second"),
    ("A003", "Amber", "Desk", "Waiting Review", None),
    ("A004", "Amber", "Desk", None, "blank-date"),
    ("A005", "Cobalt", "Desk", "2028-04-04", "old-year"),
    ("A006", "Amber", "Field", "2029-03-19", "other-channel"),
    ("A007", "Ash", "Desk", "2029-08-03", "other-segment"),
    ("A008", "Cobalt", "Desk", "2029-12-03", "year-end"),
    ("A009", "Amber", "Desk", "broken date", "invalid"),
    ("A010", "Cobalt", "Desk", "2030-01-03", "next-year"),
]
REGIONAL_HEADERS = ("Batch", "Route", "Quantity", "Base Cost")
REGIONAL = [
    ("B01", "Iris", 8, 3), ("B02", "Iris", 9, 9), ("B03", "Pine", 2, 4),
    ("B04", "Pine", 3, 5), ("B05", "Birch", 5, 6), ("B06", "Iris", 7, 2.5),
]
EXPECTED = {
    "calendar": {
        "Records": [EVENT_HEADERS, *(EVENTS[i] for i in (0, 1, 2, 4, 5, 8, 12))],
        "Monthly": [
            ("Month", "Count"),
            *(
                (f"2027-{i:02}", count)
                for i, count in enumerate((2, 0, 1, 1, 0, 0, 0, 0, 0, 0, 0, 1), 1)
            ),
            ("Unscheduled", 2),
            ("Grand Total", 17.5),
        ],
    },
    "inventory": {
        "Reorder": [
            ("SKU", "Units", "Unit Price", "Value"),
            ("S-02", 2, 4, 8),
            ("S-05", 4, 1.25, 5),
            ("S-01", 7, 2.5, 17.5),
        ],
    },
    "quality": {
        "Quality": [
            ("Team", "Samples", "Mean Score"),
            ("Alder", 3, 6),
            ("Beech", 1, 7),
            ("Cedar", 2, 12),
        ],
    },
    "heldout_calendar": {
        "Verified Records": [SCHEDULE_HEADERS, *(SCHEDULE[i] for i in (0, 1, 2, 7))],
        "Month Ledger": [
            ("Month", "Count"),
            *((f"2029-{month:02}", {1: 2, 12: 1}.get(month, 0)) for month in range(1, 13)),
            ("Waiting Review", 1), ("Grand Total", 12),
        ],
    },
    "heldout_inventory": {
        "Selected Items": [
            ("Batch", "Quantity", "Extended Cost"), ("B04", 3, 15),
            ("B06", 7, 17.5), ("B01", 8, 24),
        ],
    },
}


def build_workbook(path: Path, *, include_heldout: bool = False) -> None:
    book = Workbook()
    book.remove(book.active)
    cases = [
        ("Event Forecast", EVENT_HEADERS, [("F-01", "Launch", "2027-07-01", "east")] * 18),
        ("Monthly Archive", ("Month", "Count"), [("2027-01", 99)]),
        ("Event Register", EVENT_HEADERS, EVENTS),
        ("Stock Ledger", STOCK_HEADERS, STOCK),
        ("Quality Log", QUALITY_HEADERS, QUALITY),
    ]
    if include_heldout:
        cases.extend([
            ("Scheduling Forecast", SCHEDULE_HEADERS, [SCHEDULE[5]] * 19),
            ("Scheduling Ledger", SCHEDULE_HEADERS, SCHEDULE),
            ("Regional Inventory", REGIONAL_HEADERS, REGIONAL),
        ])
    for name, headers, rows in cases:
        sheet = book.create_sheet(name)
        if name == "Event Register":
            sheet.append(["Authoritative event register"])
            sheet.append([])
        sheet.append(headers)
        for row in rows:
            sheet.append(row)
    book.save(path)
    book.close()


def compare(task: str, output: Path, source: Path, source_bytes: bytes) -> list[str]:
    problems = []
    if source.read_bytes() != source_bytes or source.resolve() == output.resolve():
        problems.append("Source workbook was modified or reused as the destination.")
    if not output.is_file():
        return [*problems, "Workbook missing."]
    with output.open("rb") as stream:
        book = load_workbook(stream, data_only=True)
        try:
            if book.sheetnames != list(EXPECTED[task]):
                problems.append(f"Unexpected sheet names or order: {book.sheetnames}.")
            for name, expected in EXPECTED[task].items():
                if name not in book:
                    problems.append(f"Missing sheet {name}.")
                    continue
                sheet = book[name]
                actual: list[tuple[Any, ...]] = list(sheet.values)
                if actual != expected:
                    indexes = [
                        i + 1
                        for i, (left, right) in enumerate(zip(actual, expected, strict=False))
                        if left != right
                    ]
                    problems.append(
                        f"{name}: {len(actual)} rows, expected {len(expected)}. "
                        f"Different rows: {indexes[:12]}."
                    )
                if task in {"calendar", "heldout_calendar"} and name in {"Monthly", "Month Ledger"}:
                    if not sheet["A1"].font.bold or sheet.freeze_panes != "A2":
                        problems.append("Monthly summary needs bold headers and frozen first row.")
                    if task == "heldout_calendar" and not sheet["B15"].font.bold:
                        problems.append("Grand total needs bold formatting.")
        finally:
            book.close()
    if task == "heldout_calendar" and output.is_file():
        with output.open("rb") as stream:
            book = load_workbook(stream, data_only=False)
            try:
                if "Month Ledger" in book:
                    formulas = {
                        (sheet.title, cell.coordinate): cell.value
                        for sheet in book for row in sheet for cell in row if cell.data_type == "f"
                    }
                    if formulas != {("Month Ledger", "B15"): "=SUM(B2:B14)*(3)"}:
                        problems.append(f"Unexpected formula cells: {formulas}.")
            finally:
                book.close()
    return problems
