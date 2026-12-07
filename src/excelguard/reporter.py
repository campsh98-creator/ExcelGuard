"""Understandable Italian Markdown and JSON validation report generator."""

from __future__ import annotations

import datetime as dt
import json
from pathlib import Path
from typing import Any

from excelguard import __version__
from excelguard.models import BatchSummary, WorkbookReport, WorkbookStatus


def batch_to_dict(summary: BatchSummary) -> dict[str, Any]:
    """Serialize BatchSummary into a JSON-friendly dictionary."""
    return {
        "excelguard_version": __version__,
        "started_at": summary.started_at,
        "finished_at": summary.finished_at,
        "elapsed_seconds": round(summary.elapsed_seconds, 3),
        "output_dir": str(summary.output_dir),
        "cancelled": summary.cancelled,
        "counts": {
            "total": len(summary.reports),
            "validato": summary.count_by_status(WorkbookStatus.VALIDATO),
            "gia_corretto": summary.count_by_status(WorkbookStatus.GIA_CORRETTO),
            "revisione_manuale": summary.count_by_status(WorkbookStatus.REVISIONE_MANUALE),
            "da_verificare": summary.count_by_status(WorkbookStatus.DA_VERIFICARE),
            "errore": summary.count_by_status(WorkbookStatus.ERRORE),
        },
        "workbooks": [_report_to_dict(r) for r in summary.reports],
    }


def _report_to_dict(r: WorkbookReport) -> dict[str, Any]:
    return {
        "source_path": str(r.source_path),
        "output_path": str(r.output_path) if r.output_path else None,
        "original_sha256": r.original_sha256,
        "output_sha256": r.output_sha256,
        "status": r.status.value,
        "elapsed_seconds": round(r.elapsed_seconds, 3),
        "used_com": r.used_com,
        "error_detail": r.error_detail,
        "findings": [
            {
                "kind": f.kind.value,
                "severity": f.severity.value,
                "sheet": f.sheet,
                "location": f.location,
                "message": f.message,
                "auto_fixable": f.auto_fixable,
                "proposed_action": f.proposed_action.value if f.proposed_action else None,
                "current_value": f.current_value,
                "expected_value": f.expected_value,
            }
            for f in r.findings
        ],
        "changes": [
            {
                "sheet": c.sheet,
                "location": c.location,
                "action": c.action,
                "before": c.before,
                "after": c.after,
                "validated": c.validated,
            }
            for c in r.changes
        ],
        "validation": {
            "status": r.validation.status.value,
            "original_sha256_verified": r.validation.original_sha256_verified,
            "summary": r.validation.summary,
            "checks": [
                {"name": ch.name, "passed": ch.passed, "detail": ch.detail}
                for ch in r.validation.checks
            ],
        },
    }


def render_markdown_report(summary: BatchSummary) -> str:
    """Render an understandable Italian Markdown validation report."""
    lines: list[str] = [
        f"# Report di Validazione ExcelGuard v{__version__}",
        "",
        f"- **Avvio:** {summary.started_at}",
        f"- **Fine:** {summary.finished_at}",
        f"- **Durata totale:** {summary.elapsed_seconds:.2f} s",
        f"- **Cartella Output:** `{summary.output_dir}`",
        f"- **Annullato dall'utente:** {'Sì' if summary.cancelled else 'No'}",
        "",
        "## Riepilogo Esiti",
        "",
        "| Stato | Conteggio |",
        "|---|---|",
        f"| Totale analizzati | {len(summary.reports)} |",
        f"| `VALIDATO` (corretti/validati) | {summary.count_by_status(WorkbookStatus.VALIDATO)} |",
        (
            "| `GIA_CORRETTO` (identici byte-per-byte) | "
            f"{summary.count_by_status(WorkbookStatus.GIA_CORRETTO)} |"
        ),
        f"| `REVISIONE_MANUALE` | {summary.count_by_status(WorkbookStatus.REVISIONE_MANUALE)} |",
        f"| `DA_VERIFICARE` | {summary.count_by_status(WorkbookStatus.DA_VERIFICARE)} |",
        f"| `ERRORE` | {summary.count_by_status(WorkbookStatus.ERRORE)} |",
        "",
        "## Dettaglio per Workbook",
        "",
    ]

    for rep in summary.reports:
        lines.append(f"### `{rep.source_path.name}` — Stato: `{rep.status.value}`")
        lines.append("")
        lines.append(f"- **Origine:** `{rep.source_path}`")
        lines.append(
            f"- **Output:** `{rep.output_path}`"
            if rep.output_path
            else "- **Output:** *(non pubblicato)*"
        )
        lines.append(f"- **SHA-256 Originale:** `{rep.original_sha256}`")
        lines.append(f"- **SHA-256 Output:** `{rep.output_sha256 or '-'}`")
        engine_lbl = "Microsoft Excel COM" if rep.used_com else "Solo ispezione / OpenPyXL"
        lines.append(f"- **Motore usato:** {engine_lbl}")
        lines.append(f"- **Tempo elaborazione:** {rep.elapsed_seconds:.2f} s")
        lines.append(f"- **Esito validazione:** {rep.validation.summary}")
        if rep.error_detail:
            lines.append(f"- **Dettaglio errore:** {rep.error_detail}")
        lines.append("")

        if rep.findings:
            lines.append("#### Anomalie rilevate")
            lines.append("")
            lines.append("| Tipo | Severità | Posizione | Auto-correggibile | Descrizione |")
            lines.append("|---|---|---|---|---|")
            for f in rep.findings:
                msg = f.message.replace("|", "\\|")
                lines.append(
                    f"| `{f.kind.value}` | {f.severity.value} | `{f.sheet}!{f.location}` | "
                    f"{'Sì' if f.auto_fixable else 'No (Manuale)'} | {msg} |"
                )
            lines.append("")

        if rep.changes:
            lines.append("#### Riepilogo modifiche (Prima / Dopo)")
            lines.append("")
            lines.append("| Posizione | Azione | Prima | Dopo | Validata |")
            lines.append("|---|---|---|---|---|")
            for c in rep.changes:
                b_txt = (c.before or "").replace("|", "\\|")
                a_txt = (c.after or "").replace("|", "\\|")
                lines.append(
                    f"| `{c.sheet}!{c.location}` | `{c.action}` | `{b_txt}` | `{a_txt}` | "
                    f"{'Sì' if c.validated else 'No'} |"
                )
            lines.append("")

        lines.append("#### Verifiche indipendenti")
        lines.append("")
        for ch in rep.validation.checks:
            badge = "PASS" if ch.passed else "FAIL"
            lines.append(f"- **[{badge}] `{ch.name}`**: {ch.detail}")
        lines.append("")

    return "\n".join(lines)


def export_reports(
    summary: BatchSummary,
    output_dir: Path | None = None,
    basename: str | None = None,
) -> tuple[Path, Path]:
    """Write Markdown and JSON validation reports to disk and return their paths."""
    target_dir = output_dir or summary.output_dir
    target_dir.mkdir(parents=True, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    stem = basename or f"Report_ExcelGuard_{stamp}"
    md_path = target_dir / f"{stem}.md"
    json_path = target_dir / f"{stem}.json"

    md_path.write_text(render_markdown_report(summary), encoding="utf-8")
    json_path.write_text(
        json.dumps(batch_to_dict(summary), indent=2, ensure_ascii=False),
        encoding="utf-8",
    )
    return md_path, json_path
