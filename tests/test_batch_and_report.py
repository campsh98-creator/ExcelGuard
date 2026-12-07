"""Batch processing, Italian reporting, and performance benchmark tests."""

from __future__ import annotations

import json
import time
from pathlib import Path

import openpyxl

from excelguard.batch import run_batch
from excelguard.models import WorkbookStatus
from excelguard.reporter import export_reports


def test_batch_processing_and_italian_reports(tmp_path: Path) -> None:
    in_dir = tmp_path / "in"
    out_dir = tmp_path / "out"
    in_dir.mkdir()

    # Clean file
    wb1 = openpyxl.Workbook()
    ws1 = wb1.active
    ws1.title = "Foglio1"
    ws1["A1"] = "OK"
    wb1.save(in_dir / "01_ok.xlsx")
    wb1.close()

    # Lock file that must be ignored
    (in_dir / "~$01_ok.xlsx").write_bytes(b"lock")

    # Corrupted file
    (in_dir / "02_bad.xlsx").write_bytes(b"bad")

    progress_events: list[tuple[int, int, str]] = []
    summary = run_batch(
        [in_dir],
        out_dir,
        use_com=False,
        progress_cb=lambda i, t, p, r: progress_events.append((i, t, p.name)),
    )

    assert len(summary.reports) == 2
    assert summary.count_by_status(WorkbookStatus.GIA_CORRETTO) == 1
    assert summary.count_by_status(WorkbookStatus.ERRORE) == 1
    assert (out_dir / "excelguard_history.json").exists()

    md_path, json_path = export_reports(summary)
    md_txt = md_path.read_text(encoding="utf-8")
    assert "Report di Validazione ExcelGuard" in md_txt
    assert "GIA_CORRETTO" in md_txt
    assert "ERRORE" in md_txt

    parsed_json = json.loads(json_path.read_text(encoding="utf-8"))
    assert parsed_json["counts"]["total"] == 2
    assert parsed_json["counts"]["gia_corretto"] == 1


def test_performance_500_rows_analysis_and_clean_copy(tmp_path: Path) -> None:
    p = tmp_path / "large_500.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Dati"
    ws.append(["ID", "A", "B", "Somma"])
    for r in range(2, 502):
        ws.append([r - 1, r, r * 3, f"=B{r}+C{r}"])
    wb.save(p)
    wb.close()

    t0 = time.perf_counter()
    summary = run_batch([p], tmp_path / "out", use_com=False)
    elapsed = time.perf_counter() - t0

    assert summary.reports[0].status == WorkbookStatus.GIA_CORRETTO
    assert elapsed < 10.0, f"Elaborazione troppo lenta: {elapsed:.2f}s"
