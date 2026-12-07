"""Groq transport for the reviewed, pseudonymized report planner."""

from __future__ import annotations

import json
import os
import re
import ssl
import time
from collections.abc import Callable
from dataclasses import replace
from pathlib import Path
from typing import Any

from excelguard.copilot.models import ExecutionPlan, WorkbookProfile
from excelguard.copilot.privacy import Disclosure, PrivacyError

GROQ_MODEL = "openai/gpt-oss-120b"
_CREDENTIAL = "ExcelGuard/GroqCloud"
_GROQ_URL = "https://api.groq.com"
_PRIVACY_GUIDE = (
    "Values starting EG_ are private aliases. Copy aliases exactly where the request refers "
    "to them. Do not invent replacements or translate labels. Any referenced_categories lists "
    "link aliases used in the instruction to their columns. Interpret a category alias in a "
    "filter request as a filter on its linked column, separately from any dates or thresholds. "
    "Use the exact aliases in required_output_names as sheet names. "
    "Requested_output_columns are output headers. If an alias is absent from the source, "
    "use it as the label for the requested calculation, grouping, count, or aggregate. "
    "Referenced_date_literals identify custom non-date values when the instruction mentions "
    "them. For a requested undefined group use group.undefined_label. The existing engine "
    "appends that group after the months in the same sheet. "
    "Samples illustrate types only. Use null for properties that do not apply. "
    "Choose source by the instruction, column types, and likely_source when provided. "
    "Dates, comparison thresholds and multipliers in the request are literal business rules."
    " explicit_constraints lists locally resolved filter and group fields per source. "
    "Use those fields exactly. They already disambiguate dates and category columns."
)

_GROUNDED_REVIEW = {
    "type": "object",
    "additionalProperties": False,
    "required": ["issues"],
    "properties": {
        "issues": {
            "type": "array",
            "maxItems": 12,
            "items": {
                "type": "object",
                "additionalProperties": False,
                "required": ["excerpt", "reason"],
                "properties": {
                    "excerpt": {"type": "string", "minLength": 12, "maxLength": 280},
                    "reason": {"type": "string", "minLength": 1, "maxLength": 280},
                },
            },
        }
    },
}
_GROUNDED_GUIDE = (
    "JSON issues are objects with excerpt and reason. Copy excerpt verbatim from the request "
    "and use at least 12 characters. Review only material omissions or contradictions. "
    "The locally verified fields in explicit_constraints are already implemented and their "
    "column bindings are authoritative. Use no other columns for those clauses. "
    "Do not add formatting, layout, calculation, or data requirements absent from the request."
)
_ERROR_REDACTIONS = re.compile(
    r"(?i)\b(?:gsk_|sk-|ghp_|org_|proj_|project_|user_|req_)[\w-]{8,}|"
    r"\bBearer\s+[^\s,;]+|https?://[^\s`'\"]+|"
    r"[\w.+%-]+@[\w.-]+\.[a-z]{2,}|(?:\b[a-z]:[\\/]|\\\\)[^\r\n`'\"<>]+"
)


class GroqStatusError(PrivacyError):
    def __init__(self, status: int, error_type: str, code: str, message: str) -> None:
        self.details = {"status": status, "type": error_type, "code": code, "message": message}
        self.schema_failure = status == 400 and (
            code in {"json_validate_failed", "invalid_json_schema", "schema_validation_failed"}
            or bool(re.search(r"\b(?:schema|response_format|grammar|json)\b", message, re.I))
        )
        tags = ", ".join(value for value in (error_type, code) if value)
        super().__init__(f"Groq HTTP {status}{f' ({tags})' if tags else ''}: {message}")


def _safe_error_text(value: Any, secret: str | None = None) -> str:
    if not isinstance(value, str):
        return ""
    if secret:
        value = value.replace(secret, "[redatto]")
    value = _ERROR_REDACTIONS.sub("[redatto]", value)
    return " ".join(value.split())[:1000]


_FILTER_FIELDS = {
    "category_include": ("values",),
    "category_exclude": ("values",),
    "numeric_compare": ("operator", "value"),
    "date_filter": (
        "include_years",
        "exclude_years",
        "date_from",
        "date_to",
        "include_undefined",
        "include_blanks",
        "undefined_values",
    ),
}


def _report_schema(schema: dict[str, Any]) -> dict[str, Any]:
    """Use a separate JSON shape for each kind of filter on Groq."""
    fields = schema["properties"]
    filter_shape = fields["filters"]["items"]
    filter_fields = filter_shape["properties"]
    variants = [
        {
            **filter_shape,
            "properties": {
                "column": filter_fields["column"],
                "kind": {"type": "string", "enum": [kind]},
                **{name: filter_fields[name] for name in names},
            },
            "required": ["column", "kind", *(names if kind != "date_filter" else ())],
        }
        for kind, names in _FILTER_FIELDS.items()
    ]
    return {
        **schema,
        "properties": {
            **fields,
            "filters": {**fields["filters"], "items": {"anyOf": variants}},
        },
    }


def _strict_schema(schema: dict[str, Any]) -> dict[str, Any]:
    """Represent absent optional fields as null for Groq's constrained decoder."""
    if "anyOf" in schema:
        return {"anyOf": [_strict_schema(variant) for variant in schema["anyOf"]]}
    if schema["type"] == "object":
        properties = {name: _strict_schema(value) for name, value in schema["properties"].items()}
        optional = properties.keys() - set(schema.get("required", ()))
        for name in optional:
            item = properties[name]
            if item.get("type") in ("string", "integer", "number", "boolean", "array"):
                nullable = {**item, "type": [item["type"], "null"]}
                if "enum" in item:
                    nullable["enum"] = [*item["enum"], None]
                properties[name] = nullable
            else:
                properties[name] = {"anyOf": [item, {"type": "null"}]}
        return {**schema, "properties": properties, "required": list(properties)}
    if schema["type"] == "array":
        return {"type": "array", "items": _strict_schema(schema["items"])}
    return {key: value for key, value in schema.items() if key in {"type", "enum"}}


def _remove_nulls(value: Any) -> Any:
    if isinstance(value, dict):
        return {key: _remove_nulls(item) for key, item in value.items() if item is not None}
    if isinstance(value, list):
        return [_remove_nulls(item) for item in value]
    return value


def configured_api_key() -> str | None:
    """Use the app credential, then the existing environment integration."""
    import sys

    if sys.platform == "win32":
        import pywintypes
        import win32cred

        try:
            value = win32cred.CredRead(_CREDENTIAL, win32cred.CRED_TYPE_GENERIC)["CredentialBlob"]
            return value.decode("utf-16-le")
        except pywintypes.error as exc:
            if exc.winerror != 1168:  # ERROR_NOT_FOUND
                message = "Impossibile leggere la chiave da Gestione credenziali."
                raise PrivacyError(message) from None
    return os.environ.get("GROQ_API_KEY") or None


def store_api_key(key: str) -> None:
    import sys

    if sys.platform != "win32":
        raise PrivacyError("Configura GROQ_API_KEY nell'ambiente del sistema operativo.")
    import pywintypes
    import win32cred

    key = key.strip()
    if not key.startswith("gsk_") or not key.isascii() or not key[4:].isalnum():
        raise PrivacyError("Formato chiave Groq non riconosciuto.")
    try:
        win32cred.CredWrite(
            {
                "Type": win32cred.CRED_TYPE_GENERIC,
                "TargetName": _CREDENTIAL,
                "CredentialBlob": key.encode("utf-16-le"),
                "Persist": win32cred.CRED_PERSIST_LOCAL_MACHINE,
            }
        )
    except pywintypes.error:
        raise PrivacyError("Impossibile salvare la chiave in Gestione credenziali.") from None


def _request_body(
    guide: str,
    content: dict[str, Any],
    schema: dict[str, Any],
    *,
    review: bool,
    fallback: bool = False,
) -> dict[str, Any]:
    serialized = json.dumps(content, ensure_ascii=False, separators=(",", ":"))
    response_format = {
        "type": "json_schema",
        "json_schema": {
            "name": "review" if review else "report",
            "schema": _strict_schema(schema),
            "strict": True,
        },
    }
    if fallback:
        response_format = {"type": "json_object"}
        guide += f"\nReturn a JSON object matching: {json.dumps(schema, separators=(',', ':'))}"
    return {
        "model": GROQ_MODEL,
        "stream": False,
        "temperature": 0,
        "reasoning_effort": "low",
        "max_completion_tokens": 640 if review else 2000,
        "service_tier": "on_demand",
        "response_format": response_format,
        "messages": [
            {"role": "system", "content": f"{guide}\n{_PRIVACY_GUIDE}"},
            {"role": "user", "content": serialized},
        ],
    }


def plan_with_groq(
    instruction: str,
    profiles: list[WorkbookProfile],
    *,
    mode_override: str,
    disclosure: Disclosure,
    approve_payload: Callable[[str], bool],
    authorize_sample: bool = False,
    progress: Callable[[str], None] | None = None,
    diagnostics_dir: Path | None = None,
) -> ExecutionPlan:
    """Send only reviewed JSON. The approval is scoped to one body and one call."""
    from excelguard.copilot.structured import plan_structured

    events: list[dict[str, Any]] = []
    fallback_available = True

    def send_approved(body, schema, *, review):
        preview = json.dumps(body, ensure_ascii=False, indent=2)
        event = {
            "stage": "review" if review else "plan",
            "format": body["response_format"]["type"],
            "payload_bytes": len(preview.encode("utf-8")),
        }
        events.append(event)
        if event["payload_bytes"] > 30_000:
            event["result"] = "payload_too_large"
            raise PrivacyError("Payload online troppo grande. Seleziona un singolo foglio dati.")
        if not approve_payload(preview):
            event["result"] = "cancelled"
            raise PrivacyError("Invio a Groq annullato. Il payload non è stato inviato.")
        if progress:
            progress("Inferenza Groq in corso…")
        try:
            result, note = _send(body, schema, review=review)
        except GroqStatusError as exc:
            event.update(result="http_error", error=exc.details)
            raise
        except PrivacyError:
            event["result"] = "transport_blocked"
            raise
        event.update(result="invalid_json" if result.get("invalid_response") else "ok", timing=note)
        return result, note

    def ask(_model, guide, content, schema, *, review):
        nonlocal fallback_available
        if review:
            guide += f"\n{_GROUNDED_GUIDE}"
            schema = _GROUNDED_REVIEW
        else:
            schema = _report_schema(schema)
        body = _request_body(guide, content, schema, review=review)
        try:
            result, note = send_approved(body, schema, review=review)
            failure = result["issues"][0] if result.get("invalid_response") else ""
        except GroqStatusError as exc:
            if not (exc.schema_failure and fallback_available):
                raise
            failure = str(exc)
        if failure and fallback_available:
            fallback_available = False
            events[-1]["fallback_reason"] = failure
            replacement = _request_body(guide, content, schema, review=review, fallback=True)
            try:
                result, note = send_approved(replacement, schema, review=review)
            except PrivacyError as exc:
                raise PrivacyError(f"{failure} Fallback JSON: {exc}") from None
            state = "rifiutato" if result.get("invalid_response") else "verificato localmente"
            note += f" Fallback JSON {state} dopo: {failure}"
        if review and not result.get("invalid_response"):
            request = " ".join(content["request"].casefold().split())
            grounded = [
                issue["reason"]
                for issue in result["issues"]
                if " ".join(issue["excerpt"].casefold().split()) in request
            ]
            events[-1]["unsupported_review_findings"] = len(result["issues"]) - len(grounded)
            if result["issues"] and not grounded:
                result = {
                    "issues": ["La revisione Groq non cita un requisito delle istruzioni."],
                    "invalid_response": True,
                }
            else:
                result = {"issues": grounded}
        return result, note

    plan = plan_structured(
        instruction,
        profiles,
        model=GROQ_MODEL,
        mode_override=mode_override,
        progress=progress,
        online=(ask, disclosure, authorize_sample),
    )
    if diagnostics_dir is None:
        return plan
    path = diagnostics_dir / f"groq-{plan.plan_id}.json"
    try:
        diagnostics_dir.mkdir(parents=True, exist_ok=True)
        data = {
            "model": GROQ_MODEL,
            "disclosure": str(disclosure),
            "requests": events,
            "status": "blocked" if plan.has_blocking_ambiguities else "reviewed",
            "operations": len(plan.operations),
            "normalized": any(note.startswith("Parametri espliciti") for note in plan.warnings),
            "blocking_codes": [item.code for item in plan.ambiguities],
        }
        with path.open("x", encoding="utf-8") as file:
            json.dump(data, file, ensure_ascii=False, indent=2)
    except OSError:
        return replace(
            plan, warnings=(*plan.warnings, "Salvataggio diagnostica Groq non riuscito.")
        )
    return replace(plan, warnings=(*plan.warnings, f"Diagnostica Groq sanificata: {path}"))


def _send(body, schema, *, review):
    try:
        import httpx
        from groq import APIConnectionError, APIStatusError, Groq
        from jsonschema import Draft202012Validator
    except ImportError:
        message = "Dipendenze Groq mancanti. Installa ExcelGuard con l'opzione [online]."
        raise PrivacyError(message) from None
    key = configured_api_key()
    if key is None:
        raise PrivacyError("Configura una chiave Groq del piano Free prima dell'invio.")
    started = time.monotonic()
    try:
        with Groq(
            api_key=key,
            base_url=_GROQ_URL,
            timeout=45.0,
            max_retries=0,
            http_client=httpx.Client(
                verify=ssl.create_default_context(),
                trust_env=False,
                follow_redirects=False,
            ),
        ) as client:
            response = client.chat.completions.create(**body)
    except APIStatusError as exc:
        status = exc.status_code
        reason = {
            400: "richiesta o schema rifiutato",
            401: "chiave non valida",
            403: "modello o chiave non autorizzati",
            429: "quota o limite di frequenza raggiunto",
        }.get(status, "servizio non disponibile")
        data = exc.body if isinstance(exc.body, dict) else {}
        error = data.get("error", data)
        if not isinstance(error, dict):
            error = {}
        raise GroqStatusError(
            status,
            _safe_error_text(error.get("type"), key),
            _safe_error_text(error.get("code"), key),
            _safe_error_text(error.get("message"), key) or reason,
        ) from None
    except APIConnectionError:
        message = "Connessione a Groq non riuscita. Controlla rete e TLS di sistema."
        raise PrivacyError(message) from None
    elapsed = time.monotonic() - started
    usage = response.usage
    stage = "revisione" if review else "piano"
    note = (
        f"Groq {GROQ_MODEL} ({stage}): {elapsed:.2f} s, "
        f"{usage.prompt_tokens if usage else 0} token input, "
        f"{usage.completion_tokens if usage else 0} token output."
    )
    error = "Groq non ha completato la risposta entro il limite di generazione."
    if response.choices and response.choices[0].finish_reason == "stop":
        try:
            result = _remove_nulls(json.loads(response.choices[0].message.content or "null"))
        except ValueError:
            error = "Groq ha restituito JSON non valido."
        else:
            invalid = next(Draft202012Validator(schema).iter_errors(result), None)
            if invalid is None:
                return result, note
            field = ".".join(str(part) for part in invalid.absolute_path)
            error = f"Risposta Groq incompatibile con lo schema ({field or 'report'})."
    return {"issues": [error], "invalid_response": True}, note
