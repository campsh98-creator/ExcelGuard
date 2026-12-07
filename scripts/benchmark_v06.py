"""Benchmark v0.5.1 vs v0.6 AI Excel Assistant across Groq Free and local Ollama models."""

from __future__ import annotations

import argparse
import datetime as dt
import json
import math
import time
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook

from excelguard.copilot import groq_llm
from excelguard.copilot.assistant import run_assistant
from excelguard.copilot.engine import execute_copilot_plan
from excelguard.copilot.llm_providers import GROQ_MODELS, LLMConfig, ProviderKind
from excelguard.copilot.privacy import Disclosure
from excelguard.copilot.profiler import profile_workbook
from excelguard.models import WorkbookStatus

_V051_HEADERS = (
    "Codice",
    "Stato intervento",
    "Data prevista",
    "Stato amministrativo",
    "Data registrata",
    "Nota interna",
)
_V051_ROWS = [
    (
        "A01",
        "Aperto",
        dt.datetime(2027, 1, 4),
        "Sospeso",
        dt.datetime(2028, 3, 5),
        "FICTITIOUS-LILAC",
    ),
    ("A02", "Sospeso", "18/01/2027", "Chiuso", dt.datetime(2027, 1, 18), "seconda riga"),
    ("A03", "Aperto", dt.datetime(2027, 4, 3), "Chiuso", dt.datetime(2027, 3, 1), None),
    ("A04", "Sospeso", "Da assegnare", "Aperto", dt.datetime(2027, 5, 1), None),
    ("A05", "Aperto", None, "Aperto", dt.datetime(2027, 1, 1), "vuota"),
    ("A06", "Chiuso", dt.datetime(2027, 4, 5), "Aperto", dt.datetime(2027, 4, 5), "altro stato"),
    ("A07", "Aperto", dt.datetime(2028, 12, 4), "Sospeso", dt.datetime(2027, 1, 1), "altro anno"),
    ("A08", "Sospeso", "testo non valido", "Sospeso", dt.datetime(2027, 11, 1), "invalida"),
    ("A09", "Sospeso", dt.datetime(2027, 12, 4), "Chiuso", "Da assegnare", None),
    ("A10", "Aperto", dt.datetime(2026, 12, 4), "Aperto", dt.datetime(2027, 12, 1), "vecchia"),
]

INSTRUCTIONS: dict[str, str] = {
    "v051_it": (
        "Usa il foglio Registro operativo. Nella colonna Stato intervento tieni solo "
        '"Aperto" o "Sospeso". Per Data prevista tieni le date del 2027 e le righe '
        'con "Da assegnare". Escludi le date vuote, le date non valide e gli altri anni. '
        'Crea un foglio di dettaglio chiamato "Dettaglio" con tutte le colonne in ordine '
        'originale. Crea un foglio di riepilogo chiamato "Mensile" con colonne Mese e '
        "Conteggio. Raggruppa per mese di Data prevista e includi tutti i dodici mesi "
        'anche senza righe. Mostra "Da assegnare" in un gruppo dopo dicembre. '
        "Moltiplica solo il totale generale per 2,5 con una formula Excel. "
        'Usa "Totale generale" come etichetta e formatta entrambi i fogli.'
    ),
    "v051_en": (
        'Use the Registro operativo sheet. In Stato intervento, keep only "Aperto" or '
        '"Sospeso". For Data prevista keep dates in calendar year 2027 or rows marked '
        '"Da assegnare". Exclude blank dates, invalid dates and all other years. '
        'Create a detail sheet named "Dettaglio" with all columns in source order. '
        'Create a summary sheet named "Mensile" with columns Mese and Conteggio. Group by '
        "month of Data prevista and include all twelve months, even those with no rows. "
        'Show "Da assegnare" in a group after December. Multiply only the grand total by '
        '2.5 using an Excel formula. Label it "Totale generale" and format both sheets.'
    ),
    # Natural Italian phrasing without rigid v0.5.1 templates (reproduces real Dec 4 failure).
    "dec4_repro": (
        "Prendi i dati dal foglio Registro operativo (ignora Previsioni e Archivio operativo). "
        "Considera solo gli interventi in Stato intervento pari ad Aperto o Sospeso, "
        "con Data prevista nel 2027 oppure indicata come Da assegnare (scarta celle vuote, "
        "testi non validi e altri anni). Genera un foglio Dettaglio formattato con le righe "
        "filtrate nell'ordine originale e un foglio Mensile formattato con colonne Mese "
        "(formato YYYY-MM per tutti i 12 mesi del 2027, anche con 0) e Conteggio, più la riga "
        "Da assegnare dopo dicembre. In fondo aggiungi Totale generale con una formula Excel "
        "che somma i conteggi e moltiplica solo quel totale per 2,5."
    ),
    "multisheet_lookup": (
        "Usa il foglio Ordini e cerca il prezzo unitario corrispondente nel foglio Listino "
        "abbinando la colonna Prodotto. Crea un foglio formattato chiamato Dettaglio_Ordini "
        "con colonne: Ordine, Area, Prodotto, Quantita, Prezzo_Unitario, Importo, Sconto, Netto. "
        "Usa formule Excel reali per Importo (=Quantita * Prezzo_Unitario), "
        "Sconto (=IF(Quantita>=5, Importo*0.1, 0)) e Netto (=Importo - Sconto). "
        "Poi crea un secondo foglio formattato chiamato Riepilogo_Area raggruppato per Area "
        "(in ordine alfabetico) con colonne: Area, Numero_Ordini, Importo_Totale, Netto_Totale, "
        "e aggiungi in fondo una riga Totale generale con formule SUM sulle colonne numeriche."
    ),
    "multi_workbook_reconcile": (
        "Confronta i due file caricati (Budget e Consuntivo) abbinando le righe sulla colonna "
        "Centro_Costo. Crea un foglio formattato chiamato Riconciliazione con colonne: "
        "Centro_Costo, Responsabile, Budget, Consuntivo, Scostamento, Esito, ordinato per "
        "Centro_Costo crescente. Usa formule Excel reali per Scostamento (=Consuntivo - Budget) "
        'e Esito (=IF(Consuntivo>Budget, "Oltre Budget", "In Budget")). '
        "Aggiungi alla fine una riga Totale con formule SUM per Budget, Consuntivo e Scostamento."
    ),
}


def _build_v051_workbook(path: Path) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    for name, rows in [
        ("Previsioni", [_V051_ROWS[5]] * 20),
        ("Registro operativo", _V051_ROWS),
        ("Archivio operativo", _V051_ROWS[-3:]),
    ]:
        ws = wb.create_sheet(name)
        ws.append(_V051_HEADERS)
        for row in rows:
            ws.append(row)
    wb.save(path)
    wb.close()


def _build_multisheet_workbook(path: Path) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    orders = wb.create_sheet("Ordini")
    orders.append(("Ordine", "Area", "Prodotto", "Quantita"))
    orders.append(("ORD-01", "Nord", "Widget-A", 6))
    orders.append(("ORD-02", "Sud", "Widget-B", 2))
    orders.append(("ORD-03", "Nord", "Widget-B", 5))
    orders.append(("ORD-04", "Centro", "Widget-C", 3))
    orders.append(("ORD-05", "Sud", "Widget-A", 10))

    catalog = wb.create_sheet("Listino")
    catalog.append(("Prodotto", "Prezzo_Unitario"))
    catalog.append(("Widget-A", 10.0))
    catalog.append(("Widget-B", 25.0))
    catalog.append(("Widget-C", 40.0))
    wb.save(path)
    wb.close()


def _build_reconcile_workbooks(dir_path: Path) -> tuple[Path, Path]:
    p1 = dir_path / "Budget.xlsx"
    p2 = dir_path / "Consuntivo.xlsx"
    wb1 = Workbook()
    ws1 = wb1.active
    ws1.title = "Budget"
    ws1.append(("Centro_Costo", "Responsabile", "Budget"))
    ws1.append(("CC-10", "Rossi", 1000))
    ws1.append(("CC-20", "Bianchi", 2500))
    ws1.append(("CC-30", "Verdi", 1500))
    wb1.save(p1)
    wb1.close()

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "Consuntivo"
    ws2.append(("Centro_Costo", "Consuntivo"))
    ws2.append(("CC-20", 2700))
    ws2.append(("CC-10", 900))
    ws2.append(("CC-30", 1500))
    wb2.save(p2)
    wb2.close()
    return p1, p2


def prepare_inputs(case: str, work_dir: Path) -> list[Path]:
    work_dir.mkdir(parents=True, exist_ok=True)
    if case in {"v051_it", "v051_en", "dec4_repro"}:
        p = work_dir / f"{case}_source.xlsx"
        _build_v051_workbook(p)
        return [p]
    if case == "multisheet_lookup":
        p = work_dir / "multisheet_source.xlsx"
        _build_multisheet_workbook(p)
        return [p]
    if case == "multi_workbook_reconcile":
        p1, p2 = _build_reconcile_workbooks(work_dir)
        return [p1, p2]
    raise ValueError(f"Unknown case: {case}")


def _norm_cell(val: Any) -> Any:
    if isinstance(val, dt.datetime):
        return val.date().isoformat()
    if isinstance(val, dt.date):
        return val.isoformat()
    if isinstance(val, str):
        return val.strip()
    return val


def verify_oracle(
    case: str, output_path: Path, sources: list[Path], orig_hashes: list[bytes]
) -> list[str]:
    issues: list[str] = []
    for p, raw in zip(sources, orig_hashes, strict=True):
        if p.read_bytes() != raw:
            issues.append(f"Source modified: {p.name}")
    if not output_path or not output_path.is_file():
        return [*issues, "Output file missing"]

    wb_v = load_workbook(output_path, data_only=True)
    wb_f = load_workbook(output_path, data_only=False)
    try:
        if case in {"v051_it", "v051_en", "dec4_repro"}:
            if set(wb_v.sheetnames) != {"Dettaglio", "Mensile"}:
                issues.append(f"Sheets {wb_v.sheetnames} != ['Dettaglio', 'Mensile']")
                return issues
            det_rows = list(wb_v["Dettaglio"].iter_rows(values_only=True))
            expected_det = [_V051_HEADERS, *(_V051_ROWS[i] for i in [0, 1, 2, 3, 8])]
            if len(det_rows) != len(expected_det):
                issues.append(f"Dettaglio rows {len(det_rows)} != {len(expected_det)}")
            else:
                for idx, (act, exp) in enumerate(zip(det_rows, expected_det, strict=True)):
                    if tuple(_norm_cell(c) for c in act[:6]) != tuple(_norm_cell(c) for c in exp):
                        issues.append(f"Dettaglio row {idx + 1} mismatch: {act[:6]} != {exp}")
                        break

            men_rows = list(wb_v["Mensile"].iter_rows(values_only=True))
            expected_months = [
                (f"2027-{m:02}", {1: 2, 4: 1, 12: 1}.get(m, 0)) for m in range(1, 13)
            ]
            expected_men = [
                ("Mese", "Conteggio"),
                *expected_months,
                ("Da assegnare", 1),
                ("Totale generale", 12.5),
            ]
            if len(men_rows) != len(expected_men):
                issues.append(f"Mensile rows {len(men_rows)} != {len(expected_men)}")
            else:
                for idx, (act, exp) in enumerate(zip(men_rows, expected_men, strict=True)):
                    if _norm_cell(act[0]) != exp[0] or not math.isclose(
                        float(act[1]) if isinstance(act[1], (int, float)) else -999.0,
                        float(exp[1]) if isinstance(exp[1], (int, float)) else -998.0,
                        rel_tol=1e-6,
                    ) and act[1] != exp[1]:
                        issues.append(f"Mensile row {idx + 1} mismatch: {act[:2]} != {exp}")
                        break

            total_f = wb_f["Mensile"]["B15"].value
            if not isinstance(total_f, str) or not total_f.startswith("="):
                issues.append(f"Mensile!B15 is not a formula: {total_f!r}")

        elif case == "multisheet_lookup":
            if set(wb_v.sheetnames) != {"Dettaglio_Ordini", "Riepilogo_Area"}:
                issues.append(f"Sheets {wb_v.sheetnames} != ['Dettaglio_Ordini', 'Riepilogo_Area']")
                return issues
            det = list(wb_v["Dettaglio_Ordini"].iter_rows(values_only=True))
            det_f = list(wb_f["Dettaglio_Ordini"].iter_rows(values_only=True))
            if len(det) != 6:
                issues.append(f"Dettaglio_Ordini rows {len(det)} != 6")
            else:
                expected_net = [54.0, 50.0, 112.5, 120.0, 90.0]
                for idx, net in enumerate(expected_net, start=1):
                    row_v = det[idx]
                    row_f = det_f[idx]
                    if not (
                        isinstance(row_f[5], str)
                        and row_f[5].startswith("=")
                        and isinstance(row_f[6], str)
                        and row_f[6].startswith("=")
                        and isinstance(row_f[7], str)
                        and row_f[7].startswith("=")
                    ):
                        issues.append(f"Dettaglio_Ordini row {idx + 1} missing live formulas")
                        break
                    if not isinstance(row_v[7], (int, float)) or not math.isclose(
                        float(row_v[7]), net, rel_tol=1e-6
                    ):
                        issues.append(f"Dettaglio_Ordini row {idx + 1} Netto {row_v[7]} != {net}")
                        break

            rie = list(wb_v["Riepilogo_Area"].iter_rows(values_only=True))
            rie_f = list(wb_f["Riepilogo_Area"].iter_rows(values_only=True))
            # Expected: Centro(1,120,120), Nord(2,185,166.5), Sud(2,150,140), Totale(5,455,426.5)
            expected_rie = [
                ("Centro", 1, 120.0, 120.0),
                ("Nord", 2, 185.0, 166.5),
                ("Sud", 2, 150.0, 140.0),
                ("Totale generale", 5, 455.0, 426.5),
            ]
            if len(rie) != 5:
                issues.append(f"Riepilogo_Area rows {len(rie)} != 5")
            else:
                for idx, exp in enumerate(expected_rie, start=1):
                    r = rie[idx]
                    if str(r[0]).strip() != exp[0] or not (
                        isinstance(r[1], (int, float))
                        and math.isclose(float(r[1]), exp[1], rel_tol=1e-6)
                        and isinstance(r[2], (int, float))
                        and math.isclose(float(r[2]), exp[2], rel_tol=1e-6)
                        and isinstance(r[3], (int, float))
                        and math.isclose(float(r[3]), exp[3], rel_tol=1e-6)
                    ):
                        issues.append(f"Riepilogo_Area row {idx + 1} mismatch: {r[:4]} != {exp}")
                        break
                tot_f = rie_f[4]
                if not all(
                    isinstance(tot_f[c], str) and tot_f[c].startswith("=") for c in (1, 2, 3)
                ):
                    issues.append(f"Riepilogo_Area total row missing SUM formulas: {tot_f[:4]}")

        elif case == "multi_workbook_reconcile":
            if "Riconciliazione" not in wb_v.sheetnames:
                issues.append(f"Missing Riconciliazione in {wb_v.sheetnames}")
                return issues
            rec = list(wb_v["Riconciliazione"].iter_rows(values_only=True))
            rec_f = list(wb_f["Riconciliazione"].iter_rows(values_only=True))
            expected_rec = [
                ("CC-10", "Rossi", 1000.0, 900.0, -100.0, "In Budget"),
                ("CC-20", "Bianchi", 2500.0, 2700.0, 200.0, "Oltre Budget"),
                ("CC-30", "Verdi", 1500.0, 1500.0, 0.0, "In Budget"),
                ("Totale", None, 5000.0, 5100.0, 100.0, None),
            ]
            if len(rec) != 5:
                issues.append(f"Riconciliazione rows {len(rec)} != 5")
            else:
                for idx, exp in enumerate(expected_rec, start=1):
                    r = rec[idx]
                    if str(r[0]).strip() != exp[0]:
                        issues.append(f"Row {idx + 1} key {r[0]} != {exp[0]}")
                        break
                    for c_i in (2, 3, 4):
                        if not isinstance(r[c_i], (int, float)) or not math.isclose(
                            float(r[c_i]), float(exp[c_i]), rel_tol=1e-6
                        ):
                            issues.append(f"Row {idx + 1} col {c_i + 1}: {r[c_i]} != {exp[c_i]}")
                            break
                    if exp[5] is not None and str(r[5]).strip() != exp[5]:
                        issues.append(f"Row {idx + 1} Esito {r[5]} != {exp[5]}")
                        break
                for row_idx in (1, 2, 3):
                    if not (
                        isinstance(rec_f[row_idx][4], str)
                        and rec_f[row_idx][4].startswith("=")
                        and isinstance(rec_f[row_idx][5], str)
                        and rec_f[row_idx][5].startswith("=")
                    ):
                        issues.append(f"Row {row_idx + 1} missing formulas")
                        break
                tot_f = rec_f[4]
                if not all(
                    isinstance(tot_f[c], str) and tot_f[c].startswith("=") for c in (2, 3, 4)
                ):
                    issues.append(f"Totale row missing SUM formulas: {tot_f}")
    finally:
        wb_v.close()
        wb_f.close()
    return issues


def run_v051_baseline(case: str, work_dir: Path, *, use_com: bool) -> dict[str, Any]:
    sources = prepare_inputs(case, work_dir / "inputs")
    orig_hashes = [p.read_bytes() for p in sources]
    t0 = time.perf_counter()
    if len(sources) != 1:
        return {
            "engine": "v0.5.1",
            "model": "openai/gpt-oss-120b",
            "case": case,
            "passed": False,
            "elapsed": round(time.perf_counter() - t0, 2),
            "reason": "Structured mode supports 1 workbook only.",
        }
    profiles = [profile_workbook(sources[0])]
    plan = groq_llm.plan_with_groq(
        INSTRUCTIONS[case],
        profiles,
        mode_override="new_workbook",
        disclosure=Disclosure.SCHEMA,
        approve_payload=lambda _p: True,
        diagnostics_dir=work_dir / "diag_v051",
    )
    if plan.has_blocking_ambiguities:
        return {
            "engine": "v0.5.1",
            "model": "openai/gpt-oss-120b",
            "case": case,
            "passed": False,
            "elapsed": round(time.perf_counter() - t0, 2),
            "reason": "; ".join(a.message for a in plan.ambiguities),
        }
    res = execute_copilot_plan(plan, output_dir=work_dir / "out_v051", use_com=use_com)
    oracle = (
        verify_oracle(case, res.output_path, sources, orig_hashes)
        if res.output_path
        else ["No output"]
    )
    return {
        "engine": "v0.5.1",
        "model": "openai/gpt-oss-120b",
        "case": case,
        "passed": res.validation.status == WorkbookStatus.VALIDATO and not oracle,
        "elapsed": round(time.perf_counter() - t0, 2),
        "reason": "; ".join(oracle) if oracle else "OK",
    }


def run_v06_case(
    provider: ProviderKind,
    model: str,
    case: str,
    work_dir: Path,
    *,
    use_com: bool,
    timeout_sec: float,
    max_attempts: int = 4,
    max_tokens: int = 2400,
    show_progress: bool = False,
) -> dict[str, Any]:
    sources = prepare_inputs(case, work_dir / "inputs")
    orig_hashes = [p.read_bytes() for p in sources]
    cfg = LLMConfig(
        provider=provider,
        model=model,
        max_tokens=max_tokens,
        timeout_seconds=timeout_sec,
        retry_429_max_wait=45.0,
    )
    t0 = time.perf_counter()
    res = run_assistant(
        INSTRUCTIONS[case],
        sources,
        config=cfg,
        output_dir=work_dir / "out_v06",
        use_com=use_com,
        max_attempts=max_attempts,
        script_timeout_seconds=30.0,
        run_deadline_seconds=timeout_sec * 2,
        workflows_dir=work_dir / "workflows",
        progress=(lambda m: print(f"  [{time.perf_counter() - t0:5.1f}s] {m}", flush=True))
        if show_progress
        else None,
    )
    elapsed = time.perf_counter() - t0
    oracle = (
        verify_oracle(case, res.output_path, sources, orig_hashes)
        if res.output_path
        else [res.error_detail or "No output"]
    )
    return {
        "engine": f"v0.6-{provider.value}",
        "model": model,
        "case": case,
        "passed": res.status == WorkbookStatus.VALIDATO and not oracle,
        "status": res.status.value,
        "attempts": len(res.attempts),
        "elapsed": round(elapsed, 2),
        "prompt_tokens": res.total_prompt_tokens,
        "completion_tokens": res.total_completion_tokens,
        "oracle_issues": oracle,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Benchmark ExcelGuard v0.5.1 vs v0.6")
    parser.add_argument("--suite", choices=("groq", "ollama", "all"), default="groq")
    parser.add_argument(
        "--ollama-models",
        nargs="+",
        default=["gpt-oss:20b", "qwen3-coder:30b", "qwen3.5:4b"],
    )
    parser.add_argument("--no-com", action="store_true")
    parser.add_argument("--out", default="output_test/v06/benchmark_results.json")
    args = parser.parse_args()

    use_com = not args.no_com
    root = Path("output_test/v06/bench_runs")
    results: list[dict[str, Any]] = []

    if args.suite in {"groq", "all"}:
        # Run dec4_repro first with a fresh bucket so v0.5.1 is tested on capability, not 429s.
        for case in ("dec4_repro", "v051_it", "multisheet_lookup", "multi_workbook_reconcile"):
            r = run_v051_baseline(case, root / "v051" / case, use_com=use_com)
            results.append(r)
            print(f"[v0.5.1] {case}: passed={r['passed']} ({r['elapsed']}s) -> {r['reason']}")
            if case in {"dec4_repro", "v051_it"}:
                time.sleep(35.0)

        time.sleep(35.0)
        groq_full_models = ("openai/gpt-oss-120b", "openai/gpt-oss-20b")
        for case in INSTRUCTIONS:
            for model in groq_full_models:
                r = run_v06_case(
                    ProviderKind.GROQ,
                    model,
                    case,
                    root / "groq" / model.replace("/", "_") / case,
                    use_com=use_com,
                    timeout_sec=90.0,
                )
                results.append(r)
                print(
                    f"[v0.6 groq {model}] {case}: passed={r['passed']} "
                    f"att={r['attempts']} {r['elapsed']}s "
                    f"tok={r['prompt_tokens']}+{r['completion_tokens']} "
                    f"issues={r['oracle_issues']}"
                )
            time.sleep(45.0)

        # Probe qwen/qwen3.8-27b on a concise task (Groq Free enforces 1,000 OTPM on this model).
        for case in ("multi_workbook_reconcile",):
            model = "qwen/qwen3.8-27b"
            if model in GROQ_MODELS:
                r = run_v06_case(
                    ProviderKind.GROQ,
                    model,
                    case,
                    root / "groq" / model.replace("/", "_") / case,
                    use_com=use_com,
                    timeout_sec=90.0,
                )
                results.append(r)
                print(
                    f"[v0.6 groq {model}] {case}: passed={r['passed']} "
                    f"att={r['attempts']} {r['elapsed']}s "
                    f"tok={r['prompt_tokens']}+{r['completion_tokens']} "
                    f"issues={r['oracle_issues']}"
                )

    if args.suite in {"ollama", "all"}:
        for model in args.ollama_models:
            for case in ("multi_workbook_reconcile",):
                r = run_v06_case(
                    ProviderKind.OLLAMA,
                    model,
                    case,
                    root / "ollama" / model.replace(":", "_") / case,
                    use_com=use_com,
                    timeout_sec=360.0,
                    max_attempts=2,
                    max_tokens=1400,
                    show_progress=True,
                )
                results.append(r)
                print(
                    f"[v0.6 ollama {model}] {case}: passed={r['passed']} "
                    f"att={r['attempts']} {r['elapsed']}s "
                    f"tok={r['prompt_tokens']}+{r['completion_tokens']} "
                    f"issues={r['oracle_issues']}"
                )

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(results, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"Saved benchmark results to {out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
