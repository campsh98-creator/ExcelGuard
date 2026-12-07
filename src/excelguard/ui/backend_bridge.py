"""Qt-safe bridge connecting the modern UI to ExcelGuard's existing backend."""

from __future__ import annotations

import threading
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from PySide6.QtCore import QObject, Signal

from excelguard.batch import run_batch
from excelguard.copilot.assistant import AssistantRunResult, run_assistant
from excelguard.copilot.assistant_workflows import AssistantWorkflow
from excelguard.copilot.codex_provider import probe_codex_runtime
from excelguard.copilot.llm_providers import (
    CODEX_MODELS_FALLBACK,
    DEFAULT_CODEX_MODEL,
    DEFAULT_OLLAMA_MODEL,
    DEFAULT_ONLINE_MODEL,
    GROQ_MODELS,
    OLLAMA_MODELS_FALLBACK,
    OPENAI_COMPAT_PRESETS,
    LLMConfig,
    ProviderKind,
    discover_ollama_models,
    is_external_provider,
    resolve_api_key,
)
from excelguard.copilot.models import WorkbookProfile
from excelguard.copilot.privacy import Disclosure
from excelguard.models import (
    AnalysisResult,
    BatchSummary,
    CorrectionPlan,
    RulesConfig,
    WorkbookStatus,
)
from excelguard.pipeline import analyze_only


@dataclass(frozen=True)
class ProviderChoice:
    kind: ProviderKind
    label: str
    tagline: str
    default_model: str
    fallback_models: tuple[str, ...]
    requires_api_key: bool


PROVIDER_CHOICES: tuple[ProviderChoice, ...] = (
    ProviderChoice(
        kind=ProviderKind.CODEX,
        label="Codex (ChatGPT)",
        tagline="Abbonamento ChatGPT locale · Zero costi API",
        default_model=DEFAULT_CODEX_MODEL,
        fallback_models=CODEX_MODELS_FALLBACK,
        requires_api_key=False,
    ),
    ProviderChoice(
        kind=ProviderKind.GROQ,
        label="Groq (Free)",
        tagline="Cloud veloce gratuito · Richiede chiave API",
        default_model=DEFAULT_ONLINE_MODEL,
        fallback_models=GROQ_MODELS,
        requires_api_key=True,
    ),
    ProviderChoice(
        kind=ProviderKind.OLLAMA,
        label="Ollama (Offline)",
        tagline="100% locale su loopback · Nessun dato inviato",
        default_model=DEFAULT_OLLAMA_MODEL,
        fallback_models=OLLAMA_MODELS_FALLBACK,
        requires_api_key=False,
    ),
    ProviderChoice(
        kind=ProviderKind.OPENAI_COMPAT,
        label="OpenAI-compat",
        tagline="OpenRouter, Gemini, Cerebras o LM Studio",
        default_model=OPENAI_COMPAT_PRESETS["OpenRouter (Free)"][1],
        fallback_models=tuple(m for _, m in OPENAI_COMPAT_PRESETS.values()),
        requires_api_key=True,
    ),
)

_CHOICE_BY_KIND = {c.kind: c for c in PROVIDER_CHOICES}


def get_provider_choice(kind: ProviderKind | str) -> ProviderChoice:
    try:
        pk = kind if isinstance(kind, ProviderKind) else ProviderKind(str(kind))
    except ValueError:
        pk = ProviderKind.CODEX
    return _CHOICE_BY_KIND.get(pk, PROVIDER_CHOICES[0])


def build_llm_config(
    provider: ProviderKind | str,
    model: str,
    compat_url: str = "",
) -> LLMConfig:
    choice = get_provider_choice(provider)
    chosen_model = model.strip() or choice.default_model
    if choice.kind == ProviderKind.CODEX:
        return LLMConfig(
            provider=ProviderKind.CODEX,
            model=chosen_model,
            timeout_seconds=120.0,
        )
    if choice.kind == ProviderKind.OLLAMA:
        return LLMConfig(
            provider=ProviderKind.OLLAMA,
            model=chosen_model,
            max_tokens=1500,
            timeout_seconds=420.0,
        )
    if choice.kind == ProviderKind.OPENAI_COMPAT:
        return LLMConfig(
            provider=ProviderKind.OPENAI_COMPAT,
            model=chosen_model,
            base_url=compat_url.strip() or OPENAI_COMPAT_PRESETS["OpenRouter (Free)"][0],
            timeout_seconds=90.0,
        )
    return LLMConfig(
        provider=ProviderKind.GROQ,
        model=chosen_model,
        timeout_seconds=90.0,
    )


def compute_effective_status(res: AssistantRunResult) -> WorkbookStatus:
    """Enforce no-false-VALIDATO invariant when no verified output workbook exists."""
    if res.output_path is not None:
        return res.status
    if res.status == WorkbookStatus.ERRORE:
        return WorkbookStatus.ERRORE
    return WorkbookStatus.DA_VERIFICARE


def sanitize_result_summary(res: AssistantRunResult, effective_status: WorkbookStatus) -> str:
    """Return user-facing summary ensuring failed runs never claim success."""
    val_summary = res.validation.summary
    if effective_status != WorkbookStatus.VALIDATO and "con successo" in val_summary.lower():
        val_summary = "Elaborazione non completata."
    if effective_status == WorkbookStatus.VALIDATO:
        return res.explanation or val_summary
    if res.error_detail and res.error_detail not in val_summary:
        return f"{val_summary}\nDettaglio: {res.error_detail}"
    return res.error_detail or val_summary


def has_provider_credentials(config: LLMConfig) -> bool:
    if config.provider in (ProviderKind.CODEX, ProviderKind.OLLAMA):
        return True
    if not is_external_provider(config.provider, config.base_url):
        return True
    return bool(resolve_api_key(config))


class AssistantWorker(QObject):
    """Non-blocking runner for `run_assistant` using Qt signals across threads."""

    progress_changed = Signal(int, str)
    consent_requested = Signal(int, str, str, object, object)
    finished = Signal(int, object)
    failed = Signal(int, str)

    def start(
        self,
        *,
        run_id: int,
        instruction: str,
        sources: list[Path],
        config: LLMConfig,
        output_dir: Path,
        mode: str,
        disclosure: Disclosure,
        authorize_sample: bool,
        use_com: bool,
        overwrite: bool,
        workflows_dir: Path,
        cached_workflow: AssistantWorkflow | None,
        profiles: list[WorkbookProfile],
        cancel_event: threading.Event,
    ) -> threading.Thread:
        external = is_external_provider(config.provider, config.base_url)

        def approve_online(summary: str, payload: str) -> bool:
            decision = threading.Event()
            approved: list[bool] = []
            self.consent_requested.emit(run_id, summary, payload, decision, approved)
            while not decision.wait(0.08):
                if cancel_event.is_set():
                    return False
            return bool(approved and approved[0])

        def on_progress(msg: str) -> None:
            self.progress_changed.emit(run_id, msg)

        def target() -> None:
            try:
                res = run_assistant(
                    instruction,
                    sources,
                    config=config,
                    output_dir=output_dir,
                    mode=mode,
                    disclosure=disclosure,
                    authorize_sample=authorize_sample,
                    use_com=use_com,
                    overwrite=overwrite,
                    workflows_dir=workflows_dir,
                    cached_workflow=cached_workflow,
                    approve_online=approve_online if external else None,
                    progress=on_progress,
                    cancel_event=cancel_event,
                    profiles_override=profiles,
                )
                self.finished.emit(run_id, res)
            except Exception as exc:
                self.failed.emit(run_id, str(exc))

        thread = threading.Thread(target=target, daemon=True)
        thread.start()
        return thread


class ProviderProbeWorker(QObject):
    """Async runtime checker for Codex CLI / ChatGPT auth and local Ollama."""

    probed = Signal(str, bool, str, tuple, str)

    def probe(self, kind: ProviderKind, base_url: str = "") -> threading.Thread:
        def target() -> None:
            try:
                if kind == ProviderKind.CODEX:
                    st = probe_codex_runtime(timeout=15.0)
                    self.probed.emit(
                        kind.value,
                        st.ready,
                        st.detail,
                        st.models,
                        st.quota_summary or st.plan_type,
                    )
                elif kind == ProviderKind.OLLAMA:
                    ok, models, detail = discover_ollama_models(timeout=2.0)
                    self.probed.emit(kind.value, ok, detail, models, "100% Locale")
                else:
                    cfg = build_llm_config(kind, "", base_url)
                    ok = has_provider_credentials(cfg)
                    msg = (
                        "Chiave API configurata"
                        if ok
                        else "Chiave API mancante (configura nelle impostazioni)"
                    )
                    self.probed.emit(kind.value, ok, msg, (), "")
            except Exception as exc:
                self.probed.emit(kind.value, False, f"Verifica fallita: {exc}", (), "")

        thread = threading.Thread(target=target, daemon=True)
        thread.start()
        return thread


class RepairWorker(QObject):
    """Async runner for deterministic Excel analysis and batch repair."""

    analyze_progress = Signal(int, int, object, object)
    analyze_finished = Signal(object)
    repair_progress = Signal(int, int, str, object)
    repair_finished = Signal(object)
    failed = Signal(str)

    def start_analyze(self, files: list[Path], rules: RulesConfig) -> threading.Thread:
        def target() -> None:
            results: list[tuple[AnalysisResult, CorrectionPlan]] = []
            total = len(files)
            try:
                for idx, fpath in enumerate(files, start=1):
                    an, pl = analyze_only(fpath, rules=rules)
                    results.append((an, pl))
                    self.analyze_progress.emit(idx, total, an, pl)
                self.analyze_finished.emit(results)
            except Exception as exc:
                self.failed.emit(str(exc))

        thread = threading.Thread(target=target, daemon=True)
        thread.start()
        return thread

    def start_repair(
        self,
        *,
        inputs: list[Path],
        output_dir: Path,
        rules: RulesConfig,
        use_com: bool,
        cancel_event: threading.Event,
    ) -> threading.Thread:
        def target() -> None:
            try:
                summary: BatchSummary = run_batch(
                    inputs=inputs,
                    output_dir=output_dir,
                    rules=rules,
                    use_com=use_com,
                    overwrite=False,
                    progress_cb=lambda idx, total, p, rep: self.repair_progress.emit(
                        idx, total, p.name, rep
                    ),
                    cancel_event=cancel_event,
                )
                self.repair_finished.emit(summary)
            except Exception as exc:
                self.failed.emit(str(exc))

        thread = threading.Thread(target=target, daemon=True)
        thread.start()
        return thread


def result_to_snapshot(res: AssistantRunResult) -> dict[str, Any]:
    """Serialize an AssistantRunResult summary for local conversation history."""
    eff = compute_effective_status(res)
    return {
        "run_id": res.run_id,
        "status": eff.value,
        "output_path": str(res.output_path) if res.output_path else None,
        "sheets_created": list(res.sheets_created),
        "explanation": sanitize_result_summary(res, eff),
        "code": res.code,
        "from_cache": res.from_cache,
        "used_com": res.used_com,
        "provider": res.provider,
        "model": res.model,
        "elapsed_seconds": res.elapsed_seconds,
        "total_prompt_tokens": res.total_prompt_tokens,
        "total_completion_tokens": res.total_completion_tokens,
        "diagnostics_path": str(res.diagnostics_path) if res.diagnostics_path else None,
        "warnings": list(res.warnings),
        "error_detail": res.error_detail,
        "checks": [
            {"name": c.name, "passed": c.passed, "detail": c.detail}
            for c in res.validation.checks
        ],
        "attempts": [
            {
                "attempt": a.attempt,
                "phase": a.phase,
                "succeeded": a.succeeded,
                "error_summary": a.error_summary,
                "llm_seconds": a.llm_seconds,
                "exec_seconds": a.exec_seconds,
                "prompt_tokens": a.prompt_tokens,
                "completion_tokens": a.completion_tokens,
            }
            for a in res.attempts
        ],
    }
