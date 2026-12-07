"""Autonomous AI Excel Assistant: generate, sandbox-execute, self-correct, and verify."""

from __future__ import annotations

import gc
import json
import re
import threading
import time
import uuid
from collections.abc import Callable
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any

from excelguard.com_driver import ComUnavailableError, ExcelSession, is_excel_com_available
from excelguard.copilot.assistant_privacy import build_shield
from excelguard.copilot.assistant_workflows import (
    AssistantWorkflow,
    compute_exact_cache_key,
    load_cached_script,
    save_assistant_workflow,
)
from excelguard.copilot.llm_providers import (
    LLMConfig,
    LLMMessage,
    ProviderError,
    ProviderKind,
    chat_completion,
    is_external_provider,
)
from excelguard.copilot.models import WorkbookProfile
from excelguard.copilot.privacy import Disclosure, PrivacyError, UnsafeProposal
from excelguard.copilot.profiler import profile_workbook
from excelguard.copilot.sandbox import execute_in_sandbox
from excelguard.models import ValidationCheck, ValidationResult, WorkbookStatus
from excelguard.ooxml_inspector import inspect_workbook_ooxml, sha256_file
from excelguard.pipeline import _atomic_publish, _unique_output_path

_CODE_BLOCK_PY = re.compile(r"```python\s*\n(.*?)```", re.DOTALL | re.IGNORECASE)
_CODE_BLOCK_ANY = re.compile(r"```\s*\n(.*?)```", re.DOTALL)

_CODEGEN_SYSTEM = """\
You are an expert Python Excel Automation Engineer inside ExcelGuard.
Your job is to write a complete, self-contained Python 3 script that reads the uploaded Excel \
workbook(s) and writes the exact requested result workbook to `OUTPUT_PATH`.

Pre-defined variables & modules available in the execution environment (do NOT redefine them):
- `INPUT_PATHS`: `list[pathlib.Path]` of read-only input workbook copies (`INPUT_PATHS[0]` is \
the first file, `INPUT_PATHS[1]` the second, etc.).
- `OUTPUT_PATH`: `pathlib.Path` where the resulting `.xlsx` MUST be saved (`wb.save(OUTPUT_PATH)`).
- `MODE`: `"new_workbook"` (create a fresh workbook containing only requested output sheets) or \
`"transform_existing"` (load `INPUT_PATHS[0]` with `openpyxl.load_workbook(INPUT_PATHS[0])` and \
update/add sheets while keeping other sheets unless instructed otherwise).
- `openpyxl` and `Path` are already imported.
- `eg`: ExcelGuard helper module with:
  - `eg.read_table(path, sheet_name=None, header_row=None) -> (headers, rows_dicts)`
    Example: `headers, rows = eg.read_table(INPUT_PATHS[0], sheet_name="...")` -> `rows` is a \
`list[dict]`, so ALWAYS access cells by column name `row["Col"]` or `row.get("Col")`, \
NEVER by integer index `row[0]`!
    These dictionary keys disambiguate blank and duplicate headers. To preserve original headers, \
read the raw header cells with openpyxl and use them as the display labels, keeping the rows' \
values in the original column order.
  - `eg.parse_date(val) -> datetime.date | None` (handles Excel datetimes, ISO, DD/MM/YYYY, \
month names; returns None for blanks or invalid/undefined date strings)
  - `eg.to_number(val) -> float | None` (handles int/float and Italian comma decimals like "2,5")
  - `eg.is_blank(val) -> bool`
  - `eg.same_text(a, b) -> bool` (trimmed case-insensitive string equality; preferred for aliases)
  - `eg.write_table(wb, sheet_name, headers, rows, formatted=True, auto_filter=True, \
freeze_header=True, bold_last_row=False) -> Worksheet`
  - `eg.format_sheet(ws, freeze_header=True, auto_filter=True, bold_last_row=False)`
  - `eg.add_chart(ws, chart_type, title, min_col, max_col, min_row, max_row, anchor="E2")`
  - `eg.add_native_pivot(output_path, source_sheet, target_sheet, pivot_name, row_field, \
value_field, agg_func="sum") -> bool` (call AFTER `wb.save(OUTPUT_PATH)` if a native pivot is asked)
- Standard library imports allowed: `datetime`, `math`, `statistics`, `decimal`, `collections`, \
`re`, `json`, `itertools`, `functools`, `unicodedata`, `copy`, `calendar`. Do NOT import `os`, \
`subprocess`, `sys`, `socket`, `urllib`, or call `open()`, `eval()`, `exec()`.

Critical Excel & OOXML rules:
1. **English OOXML formulas only**: Always write Excel formulas with English function names \
and comma separators (e.g., `=SUM(B2:B14)`, `=AVERAGE(...)`, `=IF(C2>10, B2*0.1, 0)`), \
NEVER localized names like `=SOMMA(...)` or semicolons `;`.
2. **Preserve `EG_*` aliases literally & compare case-insensitively**: Copy `EG_S1`, `EG_C2`, \
`EG_V3` strings exactly in your code. NEVER assume an `EG_*` alias stays uppercase after local \
restoration — ALWAYS use `eg.same_text(val, "EG_V1")` or normalize BOTH sides \
(`str(val).strip().casefold() == "EG_V1".casefold()`).
3. **Sheet names & 1-based Excel rows**: Max 31 characters. In `new_workbook` mode, remove the \
default empty `"Sheet"`. Excel rows are 1-based (header = row 1, data = `2..ws.max_row`). When \
adding a total row after data, verify `SUM(...)` ends at the last data row (including any \
undefined-date row when included in the total).
4. **Dates & undefined markers**: Always check explicit undefined-date string literals \
(case-insensitive) BEFORE calling `eg.parse_date(val)`, because `eg.parse_date` returns None \
for non-date strings. Do not silently drop requested undefined groups or zero-count months.
5. **Formatting & monthly labels**: When formatted sheets are requested (or by default for \
reports), apply bold header styling, freeze panes `A2`, auto-filter, and bold grand total rows \
when present. For monthly summaries, format month keys as `YYYY-MM` (e.g. `"2027-01"`) unless \
another format is requested.

Response format:
First write a concise 1-2 sentence explanation of what the script will do (matching the user's \
language). Then provide ONE ```python ... ``` code block containing concise, runnable code \
(avoid lengthy comments).
"""

_VERIFIER_SYSTEM = """\
You are an independent Excel Output Quality Verifier.
Compare the user's instruction and input workbook manifest against the ACTUAL reopened output \
workbook digest (sheets, row counts, headers, formatting, formulas, cached values, preview rows).

Rules:
1. Check ONLY explicit requirements stated in the instruction (sheet names, columns/order, \
exact total/group labels such as "Totale generale" vs "Totale", filters, date/undefined-date \
rules, zero-count months, sorting, formulas vs values, grand total multipliers like `*2.5`, \
formatting).
2. `row_count` in `actual_output_workbook` INCLUDES the 1 header row (`data rows = row_count - 1`).
3. If the instruction explicitly keeps specific literal non-date values (e.g. `EG_V11`) in a date \
column alongside a target year, rows having that exact `EG_*` alias in that column ARE VALID \
— NEVER reject them as invalid dates! Before claiming any cell fails, compare its exact `EG_*` \
string character-for-character against the instruction. Also only check filters on the exact \
column(s) named in the filter; other unfiltered columns may legitimately hold other years or values.
4. Verify 1-based `"row"` numbers in `preview_rows` against formula ranges (e.g., if row 14 is an \
undefined-date group included in the total at row 15, `SUM(B2:B13)` is a FAIL because it omits \
row 14). Also flag unexpected zero counts when source columns list matching `referenced_values`.
5. Do NOT invent unrequested constraints or fail for harmless styling differences.
6. Require a native pivot in the digest when the instruction requests a native PivotTable. \
In privacy-masked digests, unrecognized non-numeric source text cells appear as `<TEXT_CELL>`. \
Do NOT treat `<TEXT_CELL>` as an error — verify structure, row counts, headers, numbers, dates, \
aliased terms (`EG_*`), formulas, and totals.
7. Reply starting strictly with `VERDICT: PASS` (followed by a 1-line confirmation) or \
`VERDICT: FAIL` (followed by concrete bullet points explaining what must be fixed in the Python \
script).
"""


@dataclass(frozen=True)
class AssistantAttempt:
    attempt: int
    phase: str
    code: str
    explanation: str
    succeeded: bool
    error_summary: str = ""
    llm_seconds: float = 0.0
    exec_seconds: float = 0.0
    prompt_tokens: int = 0
    completion_tokens: int = 0


@dataclass(frozen=True)
class AssistantRunResult:
    run_id: str
    status: WorkbookStatus
    output_path: Path | None
    source_sha256s: dict[str, str]
    output_sha256: str | None
    sheets_created: tuple[str, ...]
    explanation: str
    code: str
    validation: ValidationResult
    attempts: tuple[AssistantAttempt, ...] = field(default_factory=tuple)
    from_cache: bool = False
    used_com: bool = False
    provider: str = ""
    model: str = ""
    elapsed_seconds: float = 0.0
    total_prompt_tokens: int = 0
    total_completion_tokens: int = 0
    diagnostics_path: Path | None = None
    warnings: tuple[str, ...] = ()
    error_detail: str | None = None


def extract_python_code(response_text: str) -> tuple[str, str]:
    """Extract (plain_explanation, python_code) from an LLM markdown reply."""
    match = _CODE_BLOCK_PY.search(response_text)
    if match is None:
        match = _CODE_BLOCK_ANY.search(response_text)
    if match is None:
        return response_text.strip(), ""
    code = match.group(1).strip()
    explanation = (response_text[: match.start()] + response_text[match.end() :]).strip()
    explanation = re.sub(r"\n{3,}", "\n\n", explanation)
    return explanation, code


def recalculate_with_excel_com(path: Path) -> tuple[bool, str]:
    """Open workbook in headless Microsoft Excel COM, rebuild calculations, and save."""
    if not is_excel_com_available():
        return False, "Excel COM non disponibile su questo sistema."
    resolved = str(path.resolve())
    try:
        with ExcelSession() as session:
            excel = session.app
            wb = excel.Workbooks.Open(
                resolved,
                UpdateLinks=0,
                ReadOnly=False,
                IgnoreReadOnlyRecommended=True,
            )
            try:
                try:
                    excel.CalculateFullRebuild()
                except Exception:
                    excel.CalculateFull()
                wb.Save()
            finally:
                try:
                    wb.Close(SaveChanges=False)
                except Exception:
                    pass
                wb = excel = None
                gc.collect()
        return True, "Formule ricalcolate e memorizzate tramite Excel COM."
    except (ComUnavailableError, Exception) as exc:
        return False, f"Ricalcolo Excel COM non riuscito: {exc}"


def validate_generated_workbook(
    *,
    output_path: Path,
    source_paths: list[Path],
    source_sha256s: dict[str, str],
    used_com: bool,
) -> ValidationResult:
    """Independently verify source immutability, OOXML integrity, data presence, and formulas."""
    source_ok = all(
        p.is_file() and sha256_file(p) == source_sha256s[str(p)]
        for p in source_paths
    )
    inspection = inspect_workbook_ooxml(output_path)
    integrity_ok = inspection.is_valid_zip and not inspection.is_encrypted

    checks: list[ValidationCheck] = [
        ValidationCheck(
            "originals_immutability",
            source_ok,
            "SHA-256 dei file originali invariati." if source_ok else "File originale alterato!",
        ),
        ValidationCheck(
            "output_integrity",
            integrity_ok,
            inspection.error_message or "Archivio OOXML valido e non cifrato.",
        ),
    ]
    if not (source_ok and integrity_ok):
        return ValidationResult(
            status=WorkbookStatus.ERRORE,
            checks=tuple(checks),
            original_sha256_verified=source_ok,
            output_sha256=inspection.sha256,
            summary="Integrità sorgente o file di output non valida.",
        )

    non_empty_sheets = [
        sname for sname, cells in inspection.cells.items() if cells
    ]
    non_empty_ok = bool(inspection.sheets) and bool(non_empty_sheets)
    checks.append(
        ValidationCheck(
            "non_empty_output",
            non_empty_ok,
            f"Fogli popolati: {', '.join(non_empty_sheets)}"
            if non_empty_ok
            else "Il workbook generato non contiene celle popolate.",
        )
    )

    formula_errors = [
        f"{sheet}!{coord}={snap.value}"
        for sheet, cells in inspection.cells.items()
        for coord, snap in cells.items()
        if snap.is_error
    ]
    errors_ok = not formula_errors
    error_detail = "Nessun errore formula (#REF!, #NAME?, #VALUE!, #DIV/0!)."
    if formula_errors:
        hint = ""
        if any("#NAME?" in item for item in formula_errors):
            hint = " (Suggerimento: usa nomi funzione Excel in INGLESE es. SUM, AVERAGE, IF)"
        error_detail = f"Errori formule rilevati: {', '.join(formula_errors[:5])}{hint}"
    checks.append(ValidationCheck("no_formula_errors", errors_ok, error_detail))

    formula_snaps = [
        (sheet, coord, snap)
        for sheet, cells in inspection.cells.items()
        for coord, snap in cells.items()
        if snap.formula is not None
    ]
    if formula_snaps:
        missing_cache = [
            f"{sheet}!{coord}"
            for sheet, coord, snap in formula_snaps
            if snap.value is None
        ]
        recalc_ok = used_com and not missing_cache
        if not used_com:
            recalc_detail = "Valori delle formule da verificare: ricalcolo Excel non eseguito."
        elif missing_cache:
            recalc_detail = f"Valore cache mancante per formule: {', '.join(missing_cache[:5])}"
        else:
            recalc_detail = f"Tutte le {len(formula_snaps)} formule ricalcolate da Excel COM."
        checks.append(
            ValidationCheck(
                "formulas_recalculated",
                recalc_ok,
                recalc_detail,
            )
        )

    failed = [c for c in checks if not c.passed]
    status = WorkbookStatus.VALIDATO if not failed else WorkbookStatus.DA_VERIFICARE
    summary = (
        "Workbook generato e verificato con successo."
        if not failed
        else "; ".join(c.detail for c in failed[:3])
    )
    return ValidationResult(
        status=status,
        checks=tuple(checks),
        original_sha256_verified=source_ok,
        output_sha256=inspection.sha256,
        summary=summary,
    )


def _save_diagnostics(
    diagnostics_dir: Path | None,
    run_id: str,
    payload: dict[str, Any],
) -> Path | None:
    if diagnostics_dir is None:
        return None
    try:
        diagnostics_dir.mkdir(parents=True, exist_ok=True)
        path = diagnostics_dir / f"assistant-{run_id}.json"
        path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
        return path
    except OSError:
        return None


def _parse_verifier_reply(text: str) -> tuple[bool, str]:
    stripped = text.strip()
    if not stripped:
        return False, "VERDICT: FAIL\nVerifier returned an empty response."
    first, *rest = stripped.upper().splitlines()
    verdict = first.strip()
    if verdict == "VERDICT: PASS" and not any(
        line.lstrip().startswith("VERDICT:") for line in rest
    ):
        return True, stripped
    if verdict == "VERDICT: FAIL":
        return False, stripped
    return False, f"VERDICT: FAIL\n{stripped}"


def run_assistant(
    instruction: str,
    workbook_paths: list[Path],
    *,
    config: LLMConfig,
    output_dir: Path,
    mode: str = "new_workbook",
    disclosure: Disclosure = Disclosure.SCHEMA,
    authorize_sample: bool = False,
    use_com: bool = True,
    overwrite: bool = False,
    max_attempts: int = 4,
    script_timeout_seconds: float = 30.0,
    run_deadline_seconds: float = 360.0,
    workflows_dir: Path | None = None,
    cached_workflow: AssistantWorkflow | None = None,
    approve_online: Callable[[str, str], bool] | None = None,
    progress: Callable[[str], None] | None = None,
    cancel_event: threading.Event | None = None,
    profiles_override: list[WorkbookProfile] | None = None,
) -> AssistantRunResult:
    """Execute the full autonomous AI Excel Assistant loop with bounded self-correction."""
    run_started = time.perf_counter()
    run_id = uuid.uuid4().hex[:12]
    clean_instruction = instruction.strip()
    sources = [Path(p) for p in workbook_paths]
    if not sources or not clean_instruction:
        raise ValueError("Seleziona almeno un workbook e inserisci le istruzioni.")

    if progress:
        progress("Analisi struttura workbook e calcolo SHA-256…")
    source_sha256s = {str(p): sha256_file(p) for p in sources}
    if (
        profiles_override is not None
        and len(profiles_override) == len(sources)
        and all(
            profile.path.resolve() == source.resolve()
            and profile.sha256 == source_sha256s[str(source)]
            for profile, source in zip(profiles_override, sources, strict=True)
        )
    ):
        profiles = profiles_override
    else:
        profiles = [profile_workbook(p) for p in sources]
    exact_key = compute_exact_cache_key(clean_instruction, profiles, mode)
    cache_dir = (workflows_dir / ".verified_v06") if workflows_dir else None
    diagnostics_dir = (workflows_dir / ".diagnostics") if workflows_dir else None

    def _elapsed() -> float:
        return time.perf_counter() - run_started

    def _is_cancelled() -> bool:
        return cancel_event is not None and cancel_event.is_set()

    def _validate_output(path: Path) -> tuple[ValidationResult, bool]:
        def verify(used_com: bool) -> ValidationResult:
            return validate_generated_workbook(
                output_path=path,
                source_paths=sources,
                source_sha256s=source_sha256s,
                used_com=used_com,
            )

        validation = verify(False)
        if (
            use_com
            and any(check.name == "formulas_recalculated" for check in validation.checks)
            and is_excel_com_available()
        ):
            com_ok, com_msg = recalculate_with_excel_com(path)
            if com_ok:
                return verify(True), True
            warnings.append(com_msg)
            validation = verify(False)
        return validation, False

    def _can_review(validation: ValidationResult, used_com: bool) -> bool:
        return all(
            check.passed or (check.name == "formulas_recalculated" and not used_com)
            for check in validation.checks
        )

    def _publish_result(
        *,
        staged_output: Path,
        explanation: str,
        code: str,
        validation: ValidationResult,
        attempts: list[AssistantAttempt],
        used_com_flag: bool,
        from_cache: bool,
        warnings: list[str],
    ) -> AssistantRunResult:
        output_dir.mkdir(parents=True, exist_ok=True)
        suffix = sources[0].suffix if sources[0].suffix in {".xlsx", ".xlsm"} else ".xlsx"
        stem = f"{sources[0].stem}_AI"
        target_name = f"{stem}{suffix}"
        dest = _unique_output_path(output_dir, target_name, overwrite)
        _atomic_publish(staged_output, dest)
        out_sha = sha256_file(dest)
        info = inspect_workbook_ooxml(dest)

        if (
            not from_cache
            and cache_dir is not None
            and validation.status == WorkbookStatus.VALIDATO
        ):
            try:
                save_assistant_workflow(
                    name=exact_key,
                    instruction=clean_instruction,
                    mode=mode,
                    provider=config.provider.value,
                    model=config.model,
                    code=code,
                    profiles=profiles,
                    workflows_dir=cache_dir,
                    filename_stem=exact_key,
                )
            except OSError:
                warnings.append("Salvataggio nella cache verificata locale non riuscito.")

        diag_path = _save_diagnostics(
            diagnostics_dir,
            run_id,
            {
                "run_id": run_id,
                "status": validation.status.value,
                "provider": config.provider.value,
                "model": config.model,
                "from_cache": from_cache,
                "used_com": used_com_flag,
                "attempts": [
                    {
                        "attempt": a.attempt,
                        "phase": a.phase,
                        "succeeded": a.succeeded,
                        "error_summary": a.error_summary,
                        "llm_seconds": round(a.llm_seconds, 3),
                        "exec_seconds": round(a.exec_seconds, 3),
                        "prompt_tokens": a.prompt_tokens,
                        "completion_tokens": a.completion_tokens,
                    }
                    for a in attempts
                ],
                "elapsed_seconds": round(_elapsed(), 3),
            },
        )
        return AssistantRunResult(
            run_id=run_id,
            status=validation.status,
            output_path=dest,
            source_sha256s=source_sha256s,
            output_sha256=out_sha,
            sheets_created=info.sheets,
            explanation=explanation,
            code=code,
            validation=validation,
            attempts=tuple(attempts),
            from_cache=from_cache,
            used_com=used_com_flag,
            provider=config.provider.value,
            model=config.model,
            elapsed_seconds=_elapsed(),
            total_prompt_tokens=sum(a.prompt_tokens for a in attempts),
            total_completion_tokens=sum(a.completion_tokens for a in attempts),
            diagnostics_path=diag_path,
            warnings=tuple(warnings),
        )

    # 1. Verified cache or explicit saved workflow fast path (0 LLM calls)
    warnings: list[str] = []
    reusable_wf = cached_workflow
    if reusable_wf is not None and (
        reusable_wf.instruction != clean_instruction
        or reusable_wf.mode != mode
        or not reusable_wf.matches_schema(profiles)
    ):
        reusable_wf = None
    if reusable_wf is None and cache_dir is not None:
        reusable_wf = load_cached_script(exact_key, cache_dir)

    if reusable_wf is not None and reusable_wf.verify_integrity() and not _is_cancelled():
        if progress:
            progress("Workflow verificato trovato in cache: esecuzione locale (0 token)…")
        sbx = execute_in_sandbox(
            reusable_wf.code,
            sources,
            mode,
            timeout_seconds=script_timeout_seconds,
        )
        try:
            if sbx.succeeded and sbx.output_path is not None:
                val, used_com_flag = _validate_output(sbx.output_path)
                if _can_review(val, used_com_flag) and not _is_cancelled():
                    if reusable_wf.exact_cache_key != exact_key:
                        detail = "Il workflow richiede una nuova verifica per l'input corrente."
                        checks = (*val.checks, ValidationCheck("workflow_input", False, detail))
                        val = replace(
                            val,
                            status=WorkbookStatus.DA_VERIFICARE,
                            checks=checks,
                            summary="\n".join(check.detail for check in checks if not check.passed),
                        )
                    attempt = AssistantAttempt(
                        attempt=1,
                        phase="cache",
                        code=reusable_wf.code,
                        explanation="Workflow verificato riutilizzato in locale senza chiamate AI.",
                        succeeded=True,
                        exec_seconds=sbx.elapsed_seconds,
                    )
                    return _publish_result(
                        staged_output=sbx.output_path,
                        explanation=attempt.explanation,
                        code=reusable_wf.code,
                        validation=val,
                        attempts=[attempt],
                        used_com_flag=used_com_flag,
                        from_cache=True,
                        warnings=warnings,
                    )
        finally:
            sbx.cleanup()

    # 2. Build privacy shield & manifest
    external = is_external_provider(config.provider, config.base_url)
    try:
        shield, masked_instruction, manifest = build_shield(
            clean_instruction,
            profiles,
            enabled=external,
            disclosure=disclosure,
            authorize_sample=authorize_sample,
        )
    except PrivacyError as exc:
        val = ValidationResult(
            status=WorkbookStatus.ERRORE,
            checks=(ValidationCheck("privacy_gate", False, str(exc)),),
            original_sha256_verified=True,
            output_sha256=None,
            summary=str(exc),
        )
        return AssistantRunResult(
            run_id=run_id,
            status=WorkbookStatus.ERRORE,
            output_path=None,
            source_sha256s=source_sha256s,
            output_sha256=None,
            sheets_created=(),
            explanation="",
            code="",
            validation=val,
            provider=config.provider.value,
            model=config.model,
            elapsed_seconds=_elapsed(),
            error_detail=str(exc),
        )

    initial_user_payload = json.dumps(
        {
            "mode": mode,
            "instruction": masked_instruction,
            "workbooks": manifest,
        },
        ensure_ascii=False,
        separators=(",", ":"),
    )

    if external and approve_online is not None:
        summary_msg = (
            f"Invio a {config.provider.value} ({config.model}) · "
            f"Livello privacy: {disclosure.value}. "
            "File, fogli e intestazioni pseudonimizzati in locale. "
            "Il digest di verifica può includere numeri, date e formule."
        )
        if not approve_online(summary_msg, initial_user_payload):
            val = ValidationResult(
                status=WorkbookStatus.ERRORE,
                checks=(
                    ValidationCheck(
                        "online_consent", False, "Invio al provider online annullato dall'utente."
                    ),
                ),
                original_sha256_verified=True,
                output_sha256=None,
                summary="Invio online annullato.",
            )
            return AssistantRunResult(
                run_id=run_id,
                status=WorkbookStatus.ERRORE,
                output_path=None,
                source_sha256s=source_sha256s,
                output_sha256=None,
                sheets_created=(),
                explanation="",
                code="",
                validation=val,
                provider=config.provider.value,
                model=config.model,
                elapsed_seconds=_elapsed(),
                error_detail="Invio online annullato dall'utente.",
            )

    # 3. Autonomous generation -> sandbox execution -> validation -> verification loop
    def _next_retry_messages(assistant_reply: str, feedback: str) -> list[LLMMessage]:
        # Keep conversation bounded so retries never exceed free-tier TPM limits.
        return [
            LLMMessage("system", _CODEGEN_SYSTEM),
            LLMMessage("user", initial_user_payload),
            LLMMessage("assistant", assistant_reply),
            LLMMessage("user", feedback),
        ]

    conversation: list[LLMMessage] = [
        LLMMessage("system", _CODEGEN_SYSTEM),
        LLMMessage("user", initial_user_payload),
    ]
    attempts: list[AssistantAttempt] = []
    last_error = "Nessun output valido generato."
    last_phase = "init"
    last_code = ""
    last_explanation = ""
    last_validation = ValidationResult(
        status=WorkbookStatus.DA_VERIFICARE,
        checks=(),
        original_sha256_verified=True,
        output_sha256=None,
        summary="Elaborazione non completata.",
    )

    for attempt_no in range(1, max_attempts + 1):
        if _is_cancelled():
            last_phase = "cancelled"
            last_error = "Elaborazione annullata dall'utente."
            break
        if _elapsed() > run_deadline_seconds:
            last_phase = "deadline"
            last_error = f"Superato il limite massimo di tempo ({run_deadline_seconds:.0f}s)."
            break

        if progress:
            progress(f"Tentativo {attempt_no}/{max_attempts}: generazione codice ({config.model})…")
        try:
            llm_res = chat_completion(config, conversation)
        except ProviderError as exc:
            last_phase = "llm_call"
            last_error = shield.sanitize_feedback(str(exc))
            attempts.append(
                AssistantAttempt(
                    attempt=attempt_no,
                    phase="llm_call",
                    code=last_code,
                    explanation="",
                    succeeded=False,
                    error_summary=last_error,
                )
            )
            if not exc.retryable or attempt_no == max_attempts:
                break
            continue

        explanation_raw, code_masked = extract_python_code(llm_res.text)
        last_explanation = explanation_raw
        if not code_masked:
            last_phase = "extract_code"
            last_error = "La risposta dell'AI non contiene un blocco di codice ```python```."
            attempts.append(
                AssistantAttempt(
                    attempt=attempt_no,
                    phase="extract_code",
                    code="",
                    explanation=explanation_raw,
                    succeeded=False,
                    error_summary=last_error,
                    llm_seconds=llm_res.elapsed_seconds,
                    prompt_tokens=llm_res.prompt_tokens,
                    completion_tokens=llm_res.completion_tokens,
                )
            )
            conversation = _next_retry_messages(
                llm_res.text,
                "Your previous response did not contain a runnable ```python ... ``` block. "
                "Return ONLY a short explanation followed by one complete ```python``` script "
                "that reads `INPUT_PATHS` and saves the workbook to `OUTPUT_PATH`.",
            )
            continue

        try:
            code_local = shield.dealias_code(code_masked)
        except UnsafeProposal as exc:
            last_phase = "dealias"
            last_error = shield.sanitize_feedback(str(exc))
            attempts.append(
                AssistantAttempt(
                    attempt=attempt_no,
                    phase="dealias",
                    code=code_masked,
                    explanation=explanation_raw,
                    succeeded=False,
                    error_summary=last_error,
                    llm_seconds=llm_res.elapsed_seconds,
                    prompt_tokens=llm_res.prompt_tokens,
                    completion_tokens=llm_res.completion_tokens,
                )
            )
            conversation = _next_retry_messages(
                llm_res.text,
                f"Alias error: {shield.sanitize_feedback(last_error)}. "
                "Use ONLY the exact EG_* aliases from the workbook manifest and instruction.",
            )
            continue

        last_code = code_local
        if progress:
            progress(f"Tentativo {attempt_no}/{max_attempts}: esecuzione locale in sandbox…")
        sbx = execute_in_sandbox(
            code_local,
            sources,
            mode,
            timeout_seconds=script_timeout_seconds,
        )
        try:
            if not sbx.succeeded or sbx.output_path is None:
                raw_err = sbx.stderr or sbx.stdout or "Esecuzione fallita senza output."
                last_phase = "execute"
                last_error = shield.sanitize_feedback(raw_err, sbx.staging_dir)
                attempts.append(
                    AssistantAttempt(
                        attempt=attempt_no,
                        phase="execute",
                        code=code_local,
                        explanation=explanation_raw,
                        succeeded=False,
                        error_summary=last_error,
                        llm_seconds=llm_res.elapsed_seconds,
                        exec_seconds=sbx.elapsed_seconds,
                        prompt_tokens=llm_res.prompt_tokens,
                        completion_tokens=llm_res.completion_tokens,
                    )
                )
                conversation = _next_retry_messages(
                    llm_res.text,
                    f"Execution failed with the following error:\n```\n{last_error}\n```\n"
                    "Fix the Python script and output the complete corrected ```python```.",
                )
                continue

            val, used_com_flag = _validate_output(sbx.output_path)
            last_validation = val
            if not _can_review(val, used_com_flag):
                last_phase = "validate"
                last_error = shield.sanitize_feedback(val.summary, sbx.staging_dir)
                attempts.append(
                    AssistantAttempt(
                        attempt=attempt_no,
                        phase="validate",
                        code=code_local,
                        explanation=explanation_raw,
                        succeeded=False,
                        error_summary=last_error,
                        llm_seconds=llm_res.elapsed_seconds,
                        exec_seconds=sbx.elapsed_seconds,
                        prompt_tokens=llm_res.prompt_tokens,
                        completion_tokens=llm_res.completion_tokens,
                    )
                )
                conversation = _next_retry_messages(
                    llm_res.text,
                    f"Deterministic workbook validation failed:\n{last_error}\n"
                    "Fix the script and return the complete corrected ```python``` block.",
                )
                continue

            # Independent semantic verification against sanitized output digest
            if progress:
                progress(
                    f"Tentativo {attempt_no}/{max_attempts}: verifica semantica indipendente…"
                )
            digest = shield.build_output_digest(sbx.output_path)
            verify_payload = json.dumps(
                {
                    "mode": mode,
                    "instruction": masked_instruction,
                    "actual_output_workbook": digest,
                    "workbooks": manifest,
                },
                ensure_ascii=False,
                separators=(",", ":"),
            )
            try:
                verifier_tokens = (
                    350
                    if config.provider == ProviderKind.OLLAMA
                    else min(max(config.max_tokens, 1400), 1400)
                )
                verifier_cfg = replace(
                    config,
                    max_tokens=verifier_tokens,
                    reasoning_effort="medium",
                )
                ver_res = chat_completion(
                    verifier_cfg,
                    [
                        LLMMessage("system", _VERIFIER_SYSTEM),
                        LLMMessage("user", verify_payload),
                    ],
                )
                ver_ok, ver_text = _parse_verifier_reply(ver_res.text)
                ver_llm_sec = ver_res.elapsed_seconds
                ver_ptok = ver_res.prompt_tokens
                ver_ctok = ver_res.completion_tokens
            except ProviderError as exc:
                if exc.retryable and attempt_no < max_attempts:
                    time.sleep(2.0)
                    try:
                        ver_res = chat_completion(
                            verifier_cfg,
                            [
                                LLMMessage("system", _VERIFIER_SYSTEM),
                                LLMMessage("user", verify_payload),
                            ],
                        )
                        ver_ok, ver_text = _parse_verifier_reply(ver_res.text)
                        ver_llm_sec = ver_res.elapsed_seconds
                        ver_ptok = ver_res.prompt_tokens
                        ver_ctok = ver_res.completion_tokens
                    except ProviderError as exc2:
                        ver_ok = False
                        ver_text = f"VERDICT: FAIL\nVerifica semantica non completata: {exc2}"
                        ver_llm_sec = 0.0
                        ver_ptok = 0
                        ver_ctok = 0
                else:
                    ver_ok = False
                    ver_text = f"VERDICT: FAIL\nVerifica semantica non completata: {exc}"
                    ver_llm_sec = 0.0
                    ver_ptok = 0
                    ver_ctok = 0

            if _is_cancelled():
                last_phase = "cancelled"
                last_error = "Elaborazione annullata dall'utente."
                break

            if ver_ok:
                ver_line = ver_text.splitlines()[0].strip()[:240]
                verified_val = replace(
                    val,
                    checks=(
                        *val.checks,
                        ValidationCheck("semantic_verification", True, ver_line),
                    ),
                )
                attempts.append(
                    AssistantAttempt(
                        attempt=attempt_no,
                        phase="verified" if val.status == WorkbookStatus.VALIDATO else "review",
                        code=code_local,
                        explanation=explanation_raw,
                        succeeded=True,
                        error_summary="",
                        llm_seconds=llm_res.elapsed_seconds + ver_llm_sec,
                        exec_seconds=sbx.elapsed_seconds,
                        prompt_tokens=llm_res.prompt_tokens + ver_ptok,
                        completion_tokens=llm_res.completion_tokens + ver_ctok,
                    )
                )
                return _publish_result(
                    staged_output=sbx.output_path,
                    explanation=explanation_raw,
                    code=code_local,
                    validation=verified_val,
                    attempts=attempts,
                    used_com_flag=used_com_flag,
                    from_cache=False,
                    warnings=warnings,
                )

            last_phase = "semantic_review"
            last_error = shield.sanitize_feedback(ver_text, sbx.staging_dir)
            last_validation = ValidationResult(
                status=WorkbookStatus.DA_VERIFICARE,
                checks=(
                    *val.checks,
                    ValidationCheck("semantic_verification", False, last_error[:300]),
                ),
                original_sha256_verified=val.original_sha256_verified,
                output_sha256=None,
                summary=f"Verifica semantica non superata: {last_error[:200]}",
            )
            attempts.append(
                AssistantAttempt(
                    attempt=attempt_no,
                    phase="semantic_review",
                    code=code_local,
                    explanation=explanation_raw,
                    succeeded=False,
                    error_summary=last_error,
                    llm_seconds=llm_res.elapsed_seconds + ver_llm_sec,
                    exec_seconds=sbx.elapsed_seconds,
                    prompt_tokens=llm_res.prompt_tokens + ver_ptok,
                    completion_tokens=llm_res.completion_tokens + ver_ctok,
                )
            )
            conversation = _next_retry_messages(
                llm_res.text,
                "An independent check of the generated Excel output found these issues "
                f"against the instruction:\n{last_error}\n\n"
                "Update your Python script to fix every discrepancy and return the complete "
                "corrected ```python``` block.",
            )
        finally:
            sbx.cleanup()

    final_checks = tuple(c for c in last_validation.checks if c.name != f"assistant_{last_phase}")
    if (
        last_validation.status == WorkbookStatus.VALIDATO
        or not any(not c.passed for c in final_checks)
    ):
        final_checks = (
            *final_checks,
            ValidationCheck(f"assistant_{last_phase}", False, last_error[:300]),
        )
        final_summary = f"Elaborazione non completata ({last_phase}): {last_error[:200]}"
    else:
        final_summary = last_validation.summary
    final_validation = ValidationResult(
        status=WorkbookStatus.DA_VERIFICARE,
        checks=final_checks,
        original_sha256_verified=last_validation.original_sha256_verified,
        output_sha256=None,
        summary=final_summary,
    )

    diag_path = _save_diagnostics(
        diagnostics_dir,
        run_id,
        {
            "run_id": run_id,
            "status": final_validation.status.value,
            "provider": config.provider.value,
            "model": config.model,
            "from_cache": False,
            "error_detail": last_error,
            "attempts": [
                {
                    "attempt": a.attempt,
                    "phase": a.phase,
                    "succeeded": a.succeeded,
                    "error_summary": a.error_summary,
                    "llm_seconds": round(a.llm_seconds, 3),
                    "exec_seconds": round(a.exec_seconds, 3),
                    "prompt_tokens": a.prompt_tokens,
                    "completion_tokens": a.completion_tokens,
                }
                for a in attempts
            ],
            "elapsed_seconds": round(_elapsed(), 3),
        },
    )
    return AssistantRunResult(
        run_id=run_id,
        status=WorkbookStatus.DA_VERIFICARE,
        output_path=None,
        source_sha256s=source_sha256s,
        output_sha256=None,
        sheets_created=(),
        explanation=last_explanation,
        code=last_code,
        validation=final_validation,
        attempts=tuple(attempts),
        from_cache=False,
        used_com=False,
        provider=config.provider.value,
        model=config.model,
        elapsed_seconds=_elapsed(),
        total_prompt_tokens=sum(a.prompt_tokens for a in attempts),
        total_completion_tokens=sum(a.completion_tokens for a in attempts),
        diagnostics_path=diag_path,
        warnings=tuple(warnings),
        error_detail=last_error,
    )
