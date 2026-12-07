"""Command-line interface for ExcelGuard."""

from __future__ import annotations

import argparse
import sys
from dataclasses import replace
from pathlib import Path

from excelguard import __version__
from excelguard.batch import discover_workbooks, run_batch
from excelguard.copilot import (
    DocumentLoadError,
    execute_copilot_plan,
    load_instruction_document,
    load_workflow,
    parse_instructions,
    profile_workbook,
    rebind_workflow_to_workbooks,
)
from excelguard.copilot.local_llm import LOCAL_MODELS, plan_with_local_llm
from excelguard.copilot.structured import plan_structured
from excelguard.models import WorkbookStatus
from excelguard.pipeline import analyze_only
from excelguard.reporter import export_reports
from excelguard.rules import RulesConfigError, load_rules


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="excelguard",
        description=(
            "ExcelGuard — Ispezione, correzione sicura e validazione indipendente "
            "locale di workbook Excel."
        ),
    )
    parser.add_argument("--version", action="version", version=f"ExcelGuard {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    p_an = sub.add_parser("analyze", help="Analizza uno o più workbook senza creare output.")
    p_an.add_argument("inputs", nargs="+", type=Path, help="File Excel o cartelle di input.")
    p_an.add_argument("--rules", type=Path, default=None, help="File JSON regole opzionale.")

    p_rep = sub.add_parser("repair", help="Analizza, corregge in copia isolata, valida ed esporta.")
    p_rep.add_argument("inputs", nargs="+", type=Path, help="File Excel o cartelle di input.")
    p_rep.add_argument("--output", "-o", type=Path, required=True, help="Cartella di output.")
    p_rep.add_argument("--rules", type=Path, default=None, help="File JSON regole opzionale.")
    p_rep.add_argument("--no-com", action="store_true", help="Disabilita Microsoft Excel COM.")
    p_rep.add_argument(
        "--overwrite", action="store_true", help="Sovrascrivi file di output esistenti."
    )
    p_rep.add_argument("--report", action="store_true", help="Esporta report Markdown e JSON.")

    p_cop = sub.add_parser(
        "copilot", help="Esegue istruzioni in linguaggio naturale o workflow su workbook Excel."
    )
    p_cop.add_argument("inputs", nargs="+", type=Path, help="Uno o più workbook Excel.")
    p_cop.add_argument("--instruction", "-i", type=str, default=None, help="Istruzione testuale.")
    p_cop.add_argument(
        "--instruction-file",
        "-f",
        type=Path,
        default=None,
        help="Documento istruzioni (PDF, DOCX, TXT, MD).",
    )
    p_cop.add_argument("--workflow", "-w", type=Path, default=None, help="File workflow salvato.")
    p_cop.add_argument("--output", "-o", type=Path, required=True, help="Cartella di output.")
    p_cop.add_argument(
        "--mode",
        choices=("new", "transform"),
        default="new",
        help="Genera nuovo workbook (new) o trasforma copia esistente (transform).",
    )
    p_cop.add_argument("--model", choices=LOCAL_MODELS, help="Modello Ollama locale opzionale.")
    p_cop.add_argument(
        "--legacy-ollama", action="store_true", help="Con --model, usa il pianificatore v0.3."
    )
    p_cop.add_argument("--sheet", action="append", help="Foglio sorgente, uno per workbook.")
    p_cop.add_argument("--no-com", action="store_true", help="Disabilita Microsoft Excel COM.")
    p_cop.add_argument("--overwrite", action="store_true", help="Sovrascrivi output esistenti.")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)

    try:
        rules = load_rules(getattr(args, "rules", None))
    except RulesConfigError as exc:
        print(f"Errore file regole: {exc}", file=sys.stderr)
        return 2

    if args.command == "analyze":
        files = discover_workbooks(args.inputs)
        if not files:
            print("Nessun file Excel trovato nei percorsi indicati.", file=sys.stderr)
            return 1
        for fpath in files:
            analysis, plan = analyze_only(fpath, rules=rules)
            print(
                f"[{fpath.name}] anomalie={len(analysis.findings)} "
                f"correzioni_proposte={len(plan.planned_fixes)} "
                f"revisione_manuale={len(plan.manual_review_findings)} "
                f"tempo={analysis.elapsed_seconds:.2f}s"
            )
            for f in analysis.findings:
                print(f"  - ({f.severity.value}) {f.sheet}!{f.location}: {f.message}")
        return 0

    if args.command == "repair":
        summary = run_batch(
            inputs=args.inputs,
            output_dir=args.output,
            rules=rules,
            use_com=not args.no_com,
            overwrite=args.overwrite,
            progress_cb=lambda idx, total, p, r: (
                print(f"[{idx}/{total}] {p.name} -> {r.status.value} ({r.elapsed_seconds:.2f}s)")
                if r is not None
                else None
            ),
        )
        if args.report:
            md_path, json_path = export_reports(summary)
            print(f"Report esportati: {md_path} | {json_path}")

        has_error = summary.count_by_status(WorkbookStatus.ERRORE) > 0
        return 1 if has_error else 0

    if args.command == "copilot":
        files = discover_workbooks(args.inputs)
        if not files:
            print("Nessun file Excel trovato nei percorsi indicati.", file=sys.stderr)
            return 1
        profiles = [profile_workbook(p) for p in files]
        if args.sheet:
            if len(args.sheet) != len(profiles):
                print("Specifica un --sheet per ogni workbook.", file=sys.stderr)
                return 2
            profiles = [
                replace(profile, selected_sheet=sheet)
                for profile, sheet in zip(profiles, args.sheet, strict=True)
            ]
        mode_str = "transform_existing" if args.mode == "transform" else "new_workbook"

        if args.workflow is not None:
            wf = load_workflow(args.workflow)
            plan = rebind_workflow_to_workbooks(wf, profiles, mode_override=mode_str)
        else:
            parts: list[str] = []
            if args.instruction_file is not None:
                try:
                    loaded = load_instruction_document(args.instruction_file)
                    parts.append(loaded.text)
                except DocumentLoadError as exc:
                    print(f"Errore documento istruzioni: {exc}", file=sys.stderr)
                    return 2
            if args.instruction:
                parts.append(args.instruction)
            combined = "\n".join(parts).strip()
            if not combined:
                print(
                    "Specifica --instruction, --instruction-file oppure --workflow.",
                    file=sys.stderr,
                )
                return 2
            if args.model:
                planner = plan_with_local_llm if args.legacy_ollama else plan_structured
                plan = planner(
                    combined, profiles, model=args.model, mode_override=mode_str
                )
            else:
                plan = parse_instructions(combined, profiles, mode_override=mode_str)

        if plan.has_blocking_ambiguities:
            for item in plan.unsupported_requests:
                print(f"[NON SUPPORTATO] {item}", file=sys.stderr)
            for amb in plan.ambiguities:
                print(f"[{amb.severity.value}] {amb.message}", file=sys.stderr)
            return 2

        res = execute_copilot_plan(
            plan,
            output_dir=args.output,
            use_com=not args.no_com,
            overwrite=args.overwrite,
        )
        print(
            f"Status={res.validation.status.value} Output={res.output_path} "
            f"FilteredRows={res.filtered_row_count} SummaryRows={len(res.summary_rows)}"
        )
        return 0 if res.validation.status == WorkbookStatus.VALIDATO else 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
