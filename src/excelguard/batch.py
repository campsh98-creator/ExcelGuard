"""Controlled sequential batch processor with progress, cancellation, and history."""

from __future__ import annotations

import datetime as dt
import json
import threading
import time
from collections.abc import Callable
from pathlib import Path

from excelguard.models import BatchSummary, RulesConfig, WorkbookReport
from excelguard.pipeline import process_workbook

EXCEL_CANDIDATE_EXTENSIONS = {".xlsx", ".xlsm", ".xls", ".xlsb"}


def discover_workbooks(inputs: list[Path]) -> list[Path]:
    """Collect candidate Excel files from file/folder inputs, skipping temporary ~$ locks."""
    found: list[Path] = []
    seen: set[Path] = set()
    for item in inputs:
        if item.is_file():
            resolved = item.resolve()
            if not item.name.startswith("~$") and resolved not in seen:
                seen.add(resolved)
                found.append(resolved)
        elif item.is_dir():
            for child in sorted(item.iterdir()):
                if (
                    child.is_file()
                    and not child.name.startswith("~$")
                    and child.suffix.lower() in EXCEL_CANDIDATE_EXTENSIONS
                ):
                    resolved = child.resolve()
                    if resolved not in seen:
                        seen.add(resolved)
                        found.append(resolved)
    return found


def _append_history(output_dir: Path, summary: BatchSummary) -> None:
    history_file = output_dir / "excelguard_history.json"
    entries: list[dict] = []
    if history_file.exists():
        try:
            loaded = json.loads(history_file.read_text(encoding="utf-8"))
            if isinstance(loaded, list):
                entries = loaded
        except Exception:
            entries = []
    entries.append(
        {
            "started_at": summary.started_at,
            "finished_at": summary.finished_at,
            "elapsed_seconds": round(summary.elapsed_seconds, 3),
            "total": len(summary.reports),
            "cancelled": summary.cancelled,
            "workbooks": [
                {
                    "source": str(r.source_path),
                    "output": str(r.output_path) if r.output_path else None,
                    "status": r.status.value,
                    "original_sha256": r.original_sha256,
                    "output_sha256": r.output_sha256,
                    "elapsed_seconds": round(r.elapsed_seconds, 3),
                }
                for r in summary.reports
            ],
        }
    )
    output_dir.mkdir(parents=True, exist_ok=True)
    history_file.write_text(
        json.dumps(entries[-50:], indent=2, ensure_ascii=False), encoding="utf-8"
    )


def run_batch(
    inputs: list[Path],
    output_dir: Path,
    *,
    rules: RulesConfig | None = None,
    use_com: bool = True,
    overwrite: bool = False,
    progress_cb: Callable[[int, int, Path, WorkbookReport | None], None] | None = None,
    cancel_event: threading.Event | None = None,
) -> BatchSummary:
    """Process multiple workbooks sequentially with immutable originals and progress callbacks."""
    started = dt.datetime.now().isoformat(timespec="seconds")
    t0 = time.perf_counter()
    files = discover_workbooks(inputs)
    reports: list[WorkbookReport] = []
    cancelled = False
    total = len(files)

    for idx, fpath in enumerate(files, start=1):
        if cancel_event is not None and cancel_event.is_set():
            cancelled = True
            break
        if progress_cb is not None:
            progress_cb(idx - 1, total, fpath, None)
        rep = process_workbook(
            fpath,
            output_dir,
            rules=rules,
            use_com=use_com,
            overwrite=overwrite,
        )
        reports.append(rep)
        if progress_cb is not None:
            progress_cb(idx, total, fpath, rep)

    finished = dt.datetime.now().isoformat(timespec="seconds")
    summary = BatchSummary(
        started_at=started,
        finished_at=finished,
        elapsed_seconds=time.perf_counter() - t0,
        output_dir=output_dir,
        reports=tuple(reports),
        cancelled=cancelled,
    )
    _append_history(output_dir, summary)
    return summary
