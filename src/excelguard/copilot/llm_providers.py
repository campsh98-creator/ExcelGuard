"""Interchangeable LLM providers for ExcelGuard v0.6 (Groq Free, Ollama, OpenAI-compatible)."""

from __future__ import annotations

import json
import os
import re
import ssl
import sys
import time
import urllib.parse
import urllib.request
from dataclasses import dataclass
from enum import StrEnum
from typing import Any

from excelguard.copilot.groq_llm import (
    _safe_error_text,
)
from excelguard.copilot.groq_llm import (
    configured_api_key as configured_groq_key,
)
from excelguard.copilot.groq_llm import (
    store_api_key as store_groq_key,
)
from excelguard.copilot.local_llm import _DEFAULT_URL as _OLLAMA_URL
from excelguard.copilot.local_llm import _LOCAL_OPENER, _ensure_loopback_url
from excelguard.copilot.privacy import PrivacyError

GROQ_URL = "https://api.groq.com/openai/v1"
GROQ_MODELS: tuple[str, ...] = (
    "openai/gpt-oss-120b",
    "qwen/qwen3.8-27b",
    "openai/gpt-oss-20b",
)
OLLAMA_MODELS_FALLBACK: tuple[str, ...] = (
    "gpt-oss:20b",
    "qwen3-coder:30b",
    "qwen3.5:4b",
)
OPENAI_COMPAT_PRESETS: dict[str, tuple[str, str]] = {
    "OpenRouter (Free)": ("https://openrouter.ai/api/v1", "qwen/qwen3-coder:free"),
    "Google Gemini (OpenAI-compat)": (
        "https://generativelanguage.googleapis.com/v1beta/openai",
        "gemini-2.5-flash",
    ),
    "Cerebras (Free)": ("https://api.cerebras.ai/v1", "qwen-3-32b"),
    "LM Studio (Locale)": ("http://127.0.0.1:1234/v1", "local-model"),
}

# Defaults are verified and tuned by scripts/benchmark_v06.py.
DEFAULT_ONLINE_MODEL = "openai/gpt-oss-120b"
DEFAULT_OLLAMA_MODEL = "gpt-oss:20b"
DEFAULT_CODEX_MODEL = "gpt-6.2-sol"
CODEX_MODELS_FALLBACK: tuple[str, ...] = (
    "gpt-6.2-sol",
    "gpt-6.2-astra",
    "gpt-6.1-terra",
    "gpt-6.1-sol",
    "gpt-6-astra",
    "gpt-6-sol",
    "gpt-6-luna",
    "gpt-5.6-luna",
)

_COMPAT_CREDENTIAL = "ExcelGuard/OpenAICompat"
_THINK_BLOCK = re.compile(r"<think>.*?</think>", re.DOTALL | re.IGNORECASE)
_LOOPBACK_HOSTS = frozenset({"127.0.0.1", "localhost", "::1"})


class ProviderKind(StrEnum):
    GROQ = "groq"
    OLLAMA = "ollama"
    OPENAI_COMPAT = "openai_compat"
    CODEX = "codex"


@dataclass(frozen=True)
class LLMMessage:
    role: str
    content: str


@dataclass(frozen=True)
class LLMConfig:
    provider: ProviderKind
    model: str
    base_url: str = ""
    api_key: str | None = None
    temperature: float = 0.0
    max_tokens: int = 2400
    num_ctx: int = 4096
    timeout_seconds: float = 90.0
    retry_429_max_wait: float = 15.0
    reasoning_effort: str = "low"


@dataclass(frozen=True)
class LLMResult:
    text: str
    provider: ProviderKind
    model: str
    elapsed_seconds: float
    prompt_tokens: int = 0
    completion_tokens: int = 0
    finish_reason: str = "stop"


class ProviderError(RuntimeError):
    """Sanitized provider transport or quota error."""

    def __init__(
        self,
        message: str,
        *,
        status_code: int = 0,
        sanitized_detail: str = "",
        retryable: bool = False,
    ) -> None:
        super().__init__(message)
        self.status_code = status_code
        self.sanitized_detail = sanitized_detail or message
        self.retryable = retryable


def strip_thinking_tags(text: str) -> str:
    """Remove inline <think>...</think> blocks emitted by reasoning models."""
    return _THINK_BLOCK.sub("", text).strip()


def is_external_provider(provider: ProviderKind, base_url: str = "") -> bool:
    """Return True if requests leave the local loopback interface."""
    if provider == ProviderKind.OLLAMA:
        return False
    if provider in (ProviderKind.GROQ, ProviderKind.CODEX):
        return True
    parsed = urllib.parse.urlparse(base_url.strip())
    return (parsed.hostname or "").lower() not in _LOOPBACK_HOSTS


def _read_win_credential(target: str) -> str | None:
    if sys.platform != "win32":
        return None
    import pywintypes
    import win32cred

    try:
        blob = win32cred.CredRead(target, win32cred.CRED_TYPE_GENERIC)["CredentialBlob"]
        return blob.decode("utf-16-le")
    except pywintypes.error as exc:
        if exc.winerror == 1168:  # ERROR_NOT_FOUND
            return None
        raise PrivacyError(f"Impossibile leggere la credenziale {target}.") from None


def _write_win_credential(target: str, secret: str) -> None:
    if sys.platform != "win32":
        raise PrivacyError("Salvataggio credenziali supportato solo su Windows.")
    import pywintypes
    import win32cred

    cleaned = secret.strip()
    if not cleaned or not cleaned.isascii() or any(ch.isspace() for ch in cleaned):
        raise PrivacyError("Formato chiave API non valido.")
    try:
        win32cred.CredWrite(
            {
                "Type": win32cred.CRED_TYPE_GENERIC,
                "TargetName": target,
                "CredentialBlob": cleaned.encode("utf-16-le"),
                "Persist": win32cred.CRED_PERSIST_LOCAL_MACHINE,
            }
        )
    except pywintypes.error:
        raise PrivacyError("Impossibile salvare la chiave in Gestione credenziali.") from None


def configured_openai_compat_key() -> str | None:
    """Read custom OpenAI-compatible API key from Windows Credential Manager or env."""
    try:
        stored = _read_win_credential(_COMPAT_CREDENTIAL)
        if stored:
            return stored
    except PrivacyError:
        pass
    for env_name in (
        "EXCELGUARD_OPENAI_API_KEY",
        "OPENROUTER_API_KEY",
        "GEMINI_API_KEY",
        "CEREBRAS_API_KEY",
    ):
        val = os.environ.get(env_name)
        if val and val.strip():
            return val.strip()
    return None


def store_openai_compat_key(key: str) -> None:
    _write_win_credential(_COMPAT_CREDENTIAL, key)


def resolve_api_key(config: LLMConfig) -> str | None:
    if config.api_key:
        return config.api_key
    if config.provider == ProviderKind.GROQ:
        try:
            return configured_groq_key()
        except PrivacyError:
            return os.environ.get("GROQ_API_KEY") or None
    if config.provider == ProviderKind.OPENAI_COMPAT:
        return configured_openai_compat_key()
    return None


def save_provider_api_key(provider: ProviderKind, key: str) -> None:
    if provider == ProviderKind.GROQ:
        store_groq_key(key)
    elif provider == ProviderKind.OPENAI_COMPAT:
        store_openai_compat_key(key)
    elif provider == ProviderKind.CODEX:
        raise PrivacyError(
            "Codex usa l'account ChatGPT locale esistente e non richiede chiavi API."
        )
    else:
        raise PrivacyError("Il provider locale Ollama non richiede una chiave API.")


def discover_ollama_models(
    base_url: str = _OLLAMA_URL, *, timeout: float = 2.0
) -> tuple[bool, tuple[str, ...], str]:
    """Query local loopback Ollama /api/tags dynamically."""
    try:
        safe_url = _ensure_loopback_url(base_url or _OLLAMA_URL)
        req = urllib.request.Request(f"{safe_url}/api/tags")
        with _LOCAL_OPENER.open(req, timeout=timeout) as resp:
            payload = json.loads(resp.read(2 * 1024 * 1024))
        entries = payload.get("models", []) if isinstance(payload, dict) else []
        names = tuple(
            str(item["name"])
            for item in entries
            if isinstance(item, dict) and item.get("name")
        )
        if names:
            return True, names, f"Ollama attivo ({len(names)} modelli: {', '.join(names[:4])})"
        return True, OLLAMA_MODELS_FALLBACK, "Ollama attivo, nessun modello trovato."
    except (OSError, ValueError) as exc:
        return False, OLLAMA_MODELS_FALLBACK, f"Ollama non raggiungibile: {exc}"


def _validate_endpoint_url(provider: ProviderKind, base_url: str) -> str:
    if provider == ProviderKind.GROQ:
        return GROQ_URL
    if provider == ProviderKind.OLLAMA:
        return _ensure_loopback_url(base_url or _OLLAMA_URL)
    cleaned = base_url.strip().rstrip("/")
    parsed = urllib.parse.urlparse(cleaned)
    if parsed.scheme == "https" and parsed.netloc:
        return cleaned
    if parsed.scheme == "http" and (parsed.hostname or "").lower() in _LOOPBACK_HOSTS:
        return cleaned
    raise ProviderError("L'endpoint esterno richiede HTTPS (o HTTP solo su loopback locale).")


def _ollama_chat(config: LLMConfig, messages: list[LLMMessage]) -> LLMResult:
    safe_base = _validate_endpoint_url(ProviderKind.OLLAMA, config.base_url)
    payload: dict[str, Any] = {
        "model": config.model,
        "stream": False,
        "keep_alive": "5m",
        "options": {
            "temperature": config.temperature,
            "num_ctx": config.num_ctx,
            "num_predict": config.max_tokens,
        },
        "messages": [{"role": m.role, "content": m.content} for m in messages],
    }
    lower_model = config.model.lower()
    if "gpt-oss" in lower_model:
        payload["think"] = "low"
    elif "qwen3.5" in lower_model:
        payload["think"] = False

    req = urllib.request.Request(
        f"{safe_base}/api/chat",
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    started = time.perf_counter()
    try:
        with _LOCAL_OPENER.open(req, timeout=config.timeout_seconds) as resp:
            raw = json.loads(resp.read(4 * 1024 * 1024))
    except (OSError, ValueError) as exc:
        raise ProviderError(f"Errore connessione Ollama locale: {exc}", retryable=True) from exc
    elapsed = time.perf_counter() - started
    if not isinstance(raw, dict):
        raise ProviderError("Risposta Ollama non valida.", retryable=True)
    if raw.get("error"):
        raise ProviderError(f"Errore Ollama: {_safe_error_text(str(raw['error']))}")
    msg = raw.get("message") or {}
    text = strip_thinking_tags(str(msg.get("content") or ""))
    done_reason = str(raw.get("done_reason") or "stop")
    return LLMResult(
        text=text,
        provider=ProviderKind.OLLAMA,
        model=config.model,
        elapsed_seconds=elapsed,
        prompt_tokens=int(raw.get("prompt_eval_count") or 0),
        completion_tokens=int(raw.get("eval_count") or 0),
        finish_reason=done_reason,
    )


def _openai_compat_chat(config: LLMConfig, messages: list[LLMMessage]) -> LLMResult:
    try:
        import httpx
    except ImportError as exc:
        raise ProviderError("Dipendenza httpx mancante. Installa [online].") from exc

    base_url = _validate_endpoint_url(config.provider, config.base_url)
    api_key = resolve_api_key(config)
    external = is_external_provider(config.provider, base_url)
    if external and not api_key:
        label = "Groq" if config.provider == ProviderKind.GROQ else "OpenAI-compat"
        raise ProviderError(f"Chiave API {label} non configurata.")

    headers: dict[str, str] = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"

    max_comp_tokens = config.max_tokens
    if config.provider == ProviderKind.GROQ and "qwen" in config.model.lower():
        # Groq Free enforces a 1,000 OTPM cap on qwen/qwen3.8-27b.
        max_comp_tokens = min(max_comp_tokens, 950)

    body: dict[str, Any] = {
        "model": config.model,
        "stream": False,
        "temperature": config.temperature,
        "max_completion_tokens": max_comp_tokens,
        "messages": [{"role": m.role, "content": m.content} for m in messages],
    }
    if config.provider == ProviderKind.GROQ and "gpt-oss" in config.model.lower():
        body["reasoning_effort"] = config.reasoning_effort
        body["service_tier"] = "on_demand"

    endpoint = f"{base_url}/chat/completions"
    started = time.perf_counter()
    retries_429 = 0

    with httpx.Client(
        verify=ssl.create_default_context(),
        trust_env=False,
        follow_redirects=False,
        timeout=config.timeout_seconds,
    ) as client:
        while True:
            try:
                resp = client.post(endpoint, headers=headers, json=body)
            except httpx.TimeoutException as exc:
                raise ProviderError(
                    f"Timeout richiesta {config.provider.value} ({config.timeout_seconds:.0f}s).",
                    retryable=True,
                ) from exc
            except httpx.HTTPError as exc:
                raise ProviderError(
                    f"Connessione a {config.provider.value} non riuscita: "
                    f"{_safe_error_text(str(exc), api_key)}",
                    retryable=True,
                ) from exc

            if resp.status_code == 429 and retries_429 < 2:
                retry_after = resp.headers.get("retry-after", "").strip()
                try:
                    delay = float(retry_after)
                except ValueError:
                    delay = 0.0
                if delay <= 0:
                    m = re.search(r"try again in\s+(\d+(?:\.\d+)?)\s*(ms|s)\b", resp.text, re.I)
                    if m:
                        val = float(m.group(1))
                        delay = val / 1000.0 if m.group(2).lower() == "ms" else val
                if 0 < delay <= config.retry_429_max_wait:
                    retries_429 += 1
                    time.sleep(delay + 0.5)
                    continue

            if resp.status_code >= 400:
                err_msg = ""
                err_code = ""
                try:
                    data = resp.json()
                    err_obj = data.get("error", data) if isinstance(data, dict) else {}
                    if isinstance(err_obj, dict):
                        err_msg = _safe_error_text(err_obj.get("message"), api_key)
                        err_code = _safe_error_text(err_obj.get("code"), api_key)
                except ValueError:
                    err_msg = _safe_error_text(resp.text, api_key)
                reason = {
                    400: "richiesta non valida",
                    401: "chiave API non valida",
                    403: "accesso o modello non autorizzato",
                    404: "modello o endpoint non trovato",
                    413: "payload troppo grande per il piano",
                    429: "limite di frequenza o quota raggiunto (HTTP 429)",
                }.get(resp.status_code, f"errore HTTP {resp.status_code}")
                detail = f"{reason}: {err_msg}" if err_msg else reason
                if err_code:
                    detail = f"[{err_code}] {detail}"
                raise ProviderError(
                    f"{config.provider.value} HTTP {resp.status_code} ({detail})",
                    status_code=resp.status_code,
                    sanitized_detail=detail,
                    retryable=resp.status_code in {429, 500, 502, 503, 504},
                )

            try:
                data = resp.json()
            except ValueError as exc:
                raise ProviderError(
                    f"Risposta JSON non valida da {config.provider.value}.", retryable=True
                ) from exc
            break

    elapsed = time.perf_counter() - started
    choices = data.get("choices") or []
    if not choices:
        raise ProviderError(f"Nessuna risposta restituita da {config.provider.value}.")
    choice = choices[0]
    msg = choice.get("message") or {}
    text = strip_thinking_tags(str(msg.get("content") or ""))
    usage = data.get("usage") or {}
    return LLMResult(
        text=text,
        provider=config.provider,
        model=config.model,
        elapsed_seconds=elapsed,
        prompt_tokens=int(usage.get("prompt_tokens") or 0),
        completion_tokens=int(usage.get("completion_tokens") or 0),
        finish_reason=str(choice.get("finish_reason") or "stop"),
    )


def chat_completion(config: LLMConfig, messages: list[LLMMessage]) -> LLMResult:
    """Invoke the configured LLM provider with bounded timeout and sanitized errors."""
    if config.provider == ProviderKind.OLLAMA:
        return _ollama_chat(config, messages)
    if config.provider == ProviderKind.CODEX:
        from excelguard.copilot.codex_provider import codex_chat_completion

        return codex_chat_completion(config, messages)
    return _openai_compat_chat(config, messages)
