"""Measure local spreadsheet auditing and verified export on synthetic workbooks."""

from collections.abc import Callable
from pathlib import Path
from statistics import median
from tempfile import TemporaryDirectory
from time import perf_counter

from openpyxl import Workbook, load_workbook

from excelguard.analyzer import analyze_workbook
from excelguard.models import WorkbookStatus
from excelguard.pipeline import process_workbook

REPEATS = 7


def build_orders(path: Path, rows: int) -> None:
    workbook = Workbook(write_only=True)
    sheet = workbook.create_sheet("Orders")
    sheet.append(["Order", "Region", "Product", "Units", "Unit price", "Net amount"])
    for row in range(rows):
        units = row % 12 + 1
        price = (row % 8 + 1) * 2.5
        sheet.append([f"OR-{row:06d}", row % 4, f"SKU-{row % 16}", units, price, units * price])
    workbook.save(path)


def build_invoice(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Item", "Units", "Unit price", "Line total"])
    for row in range(2, 102):
        formula = None if row == 50 else f"=B{row}*C{row}"
        sheet.append([f"Item {row}", row + 2, 12.5, formula])
    workbook.save(path)
    workbook.close()


def measure(name: str, operation: Callable[[], None]) -> None:
    operation()
    samples = []
    for _ in range(REPEATS):
        start = perf_counter()
        operation()
        samples.append((perf_counter() - start) * 1000)
    print(f"{name}: {median(samples):.1f} ms median ({min(samples):.1f}–{max(samples):.1f} ms)")


def main() -> None:
    with TemporaryDirectory(prefix="excelguard-benchmark-") as directory:
        root = Path(directory)
        output = root / "output"
        for rows in (1_000, 10_000):
            source = root / f"orders-{rows}.xlsx"
            build_orders(source, rows)
            original = source.read_bytes()

            def audit(source: Path = source) -> None:
                result = analyze_workbook(source)
                assert not result.findings
                assert len(result.inspection.sheets) == 1

            def export(source: Path = source, original: bytes = original) -> None:
                report = process_workbook(source, output, use_com=False, overwrite=True)
                assert report.status == WorkbookStatus.GIA_CORRETTO
                assert report.validation.original_sha256_verified
                assert report.output_path.read_bytes() == original

            measure(f"Audit {rows:,} rows", audit)
            measure(f"Copy and validate {rows:,} rows", export)

        invoice = root / "invoice.xlsx"
        build_invoice(invoice)
        original = invoice.read_bytes()

        def repair() -> None:
            report = process_workbook(invoice, output, use_com=False, overwrite=True)
            assert report.status == WorkbookStatus.DA_VERIFICARE
            assert len(report.applied_fixes) == 1
            assert report.validation.original_sha256_verified
            assert invoice.read_bytes() == original
            workbook = load_workbook(report.output_path, read_only=True)
            try:
                assert workbook.active["D50"].value == "=B50*C50"
            finally:
                workbook.close()

        measure("Restore and check a missing formula in 100 rows", repair)


if __name__ == "__main__":
    main()
