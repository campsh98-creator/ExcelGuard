"""Local Codex CLI (App Server) provider adapter using existing ChatGPT subscription."""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import tempfile
import threading
import time
from collections.abc import Mapping
from dataclasses import dataclass
from pathlib import Path
from queue import Empty, Full, Queue
from typing import Any

from excelguard.copilot.groq_llm import _safe_error_text
from excelguard.copilot.llm_providers import (
    LLMConfig,
    LLMMessage,
    LLMResult,
    ProviderError,
    ProviderKind,
    strip_thinking_tags,
)

NESTED_CODEX_ENV_VARS: tuple[str, ...] = (
    "CODEX_THREAD_ID",
    "CODEX_SESSION_ID",
    "CODEX_SANDBOX",
    "CODEX_PERMISSION_PROFILE",
)

_INHERITED_ENV: frozenset[str] = frozenset(
    {
        "PATH",
        "SYSTEMROOT",
        "WINDIR",
        "COMSPEC",
        "PATHEXT",
        "TMP",
        "TEMP",
        "TMPDIR",
        "LANG",
        "LC_ALL",
        "USERPROFILE",
        "APPDATA",
        "LOCALAPPDATA",
        "HOME",
    }
)

_QUIET_FEATURES: tuple[str, ...] = (
    "shell_tool",
    "unified_exec",
    "code_mode",
    "js_repl",
    "browser_use",
    "hooks",
    "plugins",
    "apps",
    "multi_agent",
    "memories",
    "memory_tool",
)

_NATIVE_APPROVALS: frozenset[str] = frozenset(
    {
        "item/commandExecution/requestApproval",
        "item/fileChange/requestApproval",
    }
)
_DISPLAY_ITEMS: frozenset[str] = frozenset({"userMessage", "agentMessage", "reasoning"})
_TRANSIENT_CODEX_ERRORS: frozenset[str] = frozenset(
    {
        "rateLimitExceeded",
        "serverOverloaded",
        "flexUnavailable",
        "httpConnectionFailed",
        "responseStreamConnectionFailed",
        "responseStreamDisconnected",
        "responseTooManyFailedAttempts",
        "internalServerError",
    }
)
_FRAME_LIMIT = 512 * 1024
_VERSION_RE = re.compile(r"codex-cli\s+([0-9]+\.[0-9]+\.[0-9]+)\s*")


@dataclass(frozen=True)
class CodexRuntimeStatus:
    """Snapshot of the local Codex CLI runtime, ChatGPT auth, and included quota."""

    available: bool
    ready: bool
    executable: Path | None
    version: str
    account_type: str
    plan_type: str
    included_only: bool
    models: tuple[str, ...]
    quota_summary: str
    detail: str
    blocker: str | None = None


def check_no_nested_codex(environ: Mapping[str, str] | None = None) -> None:
    """Fail closed if running inside a nested Codex session environment."""
    env = os.environ if environ is None else environ
    found = [key for key in NESTED_CODEX_ENV_VARS if env.get(key)]
    if found:
        raise ProviderError(
            f"Sessione Codex annidata rilevata ({', '.join(found)}): esecuzione bloccata.",
            retryable=False,
        )


def clean_codex_env(environ: Mapping[str, str] | None = None) -> dict[str, str]:
    """Return a minimal OS environment without API keys or provider overrides."""
    env = os.environ if environ is None else environ
    return {k: v for k, v in env.items() if k.upper() in _INHERITED_ENV}


def find_codex_executable(environ: Mapping[str, str] | None = None) -> Path | None:
    """Locate the native Codex binary without hardcoded user-profile paths."""
    env = os.environ if environ is None else environ
    if os.name == "nt":
        direct = shutil.which("codex.exe", path=env.get("PATH"))
        if direct and Path(direct).is_file():
            return Path(direct).resolve()
        appdata = env.get("APPDATA", "")
        if appdata:
            npm_base = Path(appdata) / "npm" / "node_modules" / "@openai" / "codex"
            for plat_pkg, triple in (
                ("codex-win32-x64", "x86_64-pc-windows-msvc"),
                ("codex-win32-arm64", "aarch64-pc-windows-msvc"),
            ):
                candidate = (
                    npm_base
                    / "node_modules"
                    / "@openai"
                    / plat_pkg
                    / "vendor"
                    / triple
                    / "bin"
                    / "codex.exe"
                )
                if candidate.is_file():
                    return candidate.resolve()
        return None
    found = shutil.which("codex", path=env.get("PATH"))
    if found and Path(found).is_file():
        return Path(found).resolve()
    return None


def _codex_app_server_command(executable: Path) -> list[str]:
    cmd = [str(executable), "app-server", "--stdio", "--strict-config"]
    for feature in _QUIET_FEATURES:
        cmd.extend(("--disable", feature))
    cmd.extend(("-c", 'web_search="disabled"', "-c", "mcp_servers={}"))
    return cmd


def _kill_tree(proc: subprocess.Popen[bytes] | None) -> None:
    if proc is None or proc.poll() is not None:
        return
    if os.name == "nt":
        try:
            subprocess.run(
                ["taskkill", "/T", "/F", "/PID", str(proc.pid)],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=5,
                check=False,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except (OSError, subprocess.SubprocessError):
            proc.kill()
    else:
        proc.kill()


def _is_transient_turn_error(err: Any) -> bool:
    if not isinstance(err, dict):
        return False
    info = err.get("codexErrorInfo")
    if isinstance(info, str):
        return info in _TRANSIENT_CODEX_ERRORS
    if isinstance(info, dict):
        kind = info.get("type") or next(iter(info.keys()), "")
        return str(kind) in _TRANSIENT_CODEX_ERRORS
    return False


class _CodexAppServer:
    """Managed single-turn stdio JSON-RPC client for official `codex app-server`."""

    def __init__(
        self,
        command: list[str],
        *,
        env: dict[str, str] | None,
        timeout: float,
    ) -> None:
        self._command = command
        self._env = env
        self._timeout = max(5.0, float(timeout))
        self._tmpdir: tempfile.TemporaryDirectory[str] | None = None
        self._proc: subprocess.Popen[bytes] | None = None
        self._lock = threading.RLock()
        self._messages: Queue[dict[str, Any] | None] = Queue(maxsize=512)
        self._stderr_tail: list[str] = []
        self._req_id = 0
        self._t_out: threading.Thread | None = None
        self._t_err: threading.Thread | None = None
        self._closed = False

    def __enter__(self) -> _CodexAppServer:
        self._tmpdir = tempfile.TemporaryDirectory(
            prefix="excelguard-codex-", ignore_cleanup_errors=True
        )
        cwd = Path(self._tmpdir.name)
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        try:
            self._proc = subprocess.Popen(
                self._command,
                cwd=cwd,
                env=self._env,
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                creationflags=creationflags,
            )
        except OSError as exc:
            self.close()
            raise ProviderError(
                f"Impossibile avviare Codex App Server: {exc}", retryable=False
            ) from exc

        self._t_out = threading.Thread(target=self._read_stdout, daemon=True)
        self._t_err = threading.Thread(target=self._read_stderr, daemon=True)
        self._t_out.start()
        self._t_err.start()
        return self

    def __exit__(self, *_args: object) -> None:
        self.close()

    def _read_stdout(self) -> None:
        assert self._proc is not None and self._proc.stdout is not None
        try:
            while line := self._proc.stdout.readline(_FRAME_LIMIT + 1):
                if len(line) > _FRAME_LIMIT or not line.endswith(b"\n"):
                    break
                try:
                    msg = json.loads(line)
                except ValueError:
                    continue
                if isinstance(msg, dict) and msg:
                    self._messages.put(msg, timeout=0.5)
        except (OSError, ValueError, Full):
            pass
        finally:
            try:
                self._messages.put(None, timeout=0.25)
            except Full:
                pass

    def _read_stderr(self) -> None:
        assert self._proc is not None and self._proc.stderr is not None
        try:
            for raw in self._proc.stderr:
                line = raw.decode("utf-8", errors="replace").rstrip()
                if line:
                    self._stderr_tail.append(line)
                    if len(self._stderr_tail) > 30:
                        self._stderr_tail.pop(0)
        except (OSError, ValueError):
            pass

    def send(self, payload: dict[str, Any]) -> None:
        with self._lock:
            if self._closed or self._proc is None or self._proc.stdin is None:
                raise ProviderError("Trasporto Codex App Server non disponibile.", retryable=False)
            try:
                self._proc.stdin.write((json.dumps(payload) + "\n").encode("utf-8"))
                self._proc.stdin.flush()
            except (OSError, ValueError):
                raise ProviderError(
                    "Connessione Codex App Server chiusa.", retryable=True
                ) from None

    def _deny_server_request(self, msg: dict[str, Any]) -> None:
        req_id = msg.get("id")
        method = msg.get("method")
        if method in _NATIVE_APPROVALS:
            self.send({"id": req_id, "result": {"decision": "decline"}})
        else:
            self.send(
                {
                    "id": req_id,
                    "error": {"code": -32601, "message": "ExcelGuard denies tool requests"},
                }
            )

    def _receive(self, deadline: float) -> dict[str, Any]:
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            raise ProviderError(
                f"Timeout Codex App Server ({self._timeout:.0f}s).", retryable=True
            )
        try:
            msg = self._messages.get(timeout=remaining)
        except Empty:
            raise ProviderError(
                f"Timeout risposta Codex App Server ({self._timeout:.0f}s).", retryable=True
            ) from None
        if msg is None:
            tail = _safe_error_text("; ".join(self._stderr_tail[-3:]))
            detail = f": {tail}" if tail else ""
            raise ProviderError(
                f"Codex App Server terminato inattesamente{detail}", retryable=False
            )
        return msg

    def request(self, method: str, params: dict[str, Any], deadline: float) -> dict[str, Any]:
        with self._lock:
            self._req_id += 1
            rid = self._req_id
            self.send({"id": rid, "method": method, "params": params})
        while True:
            msg = self._receive(deadline)
            if "id" in msg and "method" in msg:
                self._deny_server_request(msg)
                raise ProviderError(
                    f"Richiesta tool non consentita da Codex durante {method}: {msg['method']}",
                    retryable=False,
                )
            if msg.get("id") == rid:
                if "error" in msg or not isinstance(msg.get("result"), dict):
                    err = _safe_error_text(str(msg.get("error") or ""))
                    raise ProviderError(
                        f"Codex ha rifiutato {method}: {err}", retryable=False
                    )
                return msg["result"]

    def run_turn(self, thread_id: str, prompt: str, deadline: float) -> str:
        turn_res = self.request(
            "turn/start",
            {
                "threadId": thread_id,
                "input": [{"type": "text", "text": prompt, "text_elements": []}],
            },
            deadline,
        )
        turn_id = (turn_res.get("turn") or {}).get("id")
        if not isinstance(turn_id, str) or not turn_id:
            raise ProviderError(
                "Codex turn/start non ha restituito un turn ID valido.", retryable=False
            )

        chunks: list[str] = []
        while True:
            msg = self._receive(deadline)
            method = msg.get("method")
            if method and "id" in msg:
                self._deny_server_request(msg)
                try:
                    self.send(
                        {
                            "id": 999999,
                            "method": "turn/interrupt",
                            "params": {"threadId": thread_id, "turnId": turn_id},
                        }
                    )
                except ProviderError:
                    pass
                raise ProviderError(
                    f"Richiesta tool non autorizzata durante il turno Codex: {method}",
                    retryable=False,
                )
            params = msg.get("params")
            if not isinstance(params, dict) or params.get("threadId") != thread_id:
                continue
            if method == "turn/completed":
                turn = params.get("turn") or {}
                if turn.get("id") != turn_id:
                    continue
                status = turn.get("status")
                if status != "completed":
                    err_obj = turn.get("error")
                    err = _safe_error_text(str(err_obj or status))
                    raise ProviderError(
                        f"Turno Codex non completato: {err}",
                        retryable=_is_transient_turn_error(err_obj),
                    )
                items = turn.get("items") or []
                for item in items:
                    if item.get("type") not in _DISPLAY_ITEMS:
                        raise ProviderError(
                            f"Elemento Codex non consentito: {item.get('type')}",
                            retryable=False,
                        )
                final = "".join(
                    str(item.get("text") or "")
                    for item in items
                    if item.get("type") == "agentMessage"
                )
                return final or "".join(chunks)
            if params.get("turnId") != turn_id:
                continue
            if method in ("item/started", "item/completed"):
                itype = (params.get("item") or {}).get("type")
                if itype not in _DISPLAY_ITEMS:
                    raise ProviderError(
                        f"Codex ha tentato un'azione non consentita ({itype}).",
                        retryable=False,
                    )
            elif method == "item/agentMessage/delta":
                delta = params.get("delta")
                if isinstance(delta, str):
                    chunks.append(delta)

    def close(self) -> None:
        with self._lock:
            if self._closed:
                return
            self._closed = True
            proc = self._proc
        if proc is not None:
            try:
                if proc.stdin:
                    proc.stdin.close()
            except OSError:
                pass
            try:
                proc.wait(timeout=2)
            except subprocess.TimeoutExpired:
                _kill_tree(proc)
                try:
                    proc.wait(timeout=2)
                except subprocess.TimeoutExpired:
                    pass
            for pipe in (proc.stdout, proc.stderr):
                if pipe is not None:
                    try:
                        pipe.close()
                    except OSError:
                        pass
        if self._t_out is not None:
            self._t_out.join(timeout=1)
        if self._t_err is not None:
            self._t_err.join(timeout=1)
        if self._tmpdir is not None:
            try:
                self._tmpdir.cleanup()
            except OSError:
                pass
            self._tmpdir = None


def _validate_chatgpt_entitlement(
    account_resp: dict[str, Any],
    rate_resp: dict[str, Any],
) -> tuple[str, str, bool, str]:
    account = account_resp.get("account") or {}
    acct_type = str(account.get("type") or "")
    plan_type = str(account.get("planType") or "")
    if acct_type != "chatgpt":
        raise ProviderError(
            "Codex non autenticato con account ChatGPT (esegui `codex login`).",
            retryable=False,
        )

    limits = rate_resp.get("rateLimits") or {}
    credits = limits.get("credits") or {}
    if credits.get("hasCredits") is True or credits.get("unlimited") is True:
        raise ProviderError(
            "Codex segnala crediti a consumo/illimitati: bloccato per evitare addebiti API.",
            retryable=False,
        )

    windows: list[str] = []
    exhausted = False
    for label, key in (("5h", "primary"), ("7d", "secondary")):
        win = limits.get(key) or {}
        used = win.get("usedPercent")
        if type(used) in (int, float) and 0 <= used <= 100:
            rem = max(0, 100 - int(used))
            windows.append(f"{label}: {rem}% residuo")
            if rem <= 0:
                exhausted = True

    if not windows:
        raise ProviderError(
            "Finestre quota ChatGPT non disponibili da Codex: esecuzione bloccata.",
            retryable=False,
        )
    if exhausted:
        raise ProviderError(
            f"Quota ChatGPT Codex esaurita ({', '.join(windows)}).",
            retryable=False,
        )
    return acct_type, plan_type, True, ", ".join(windows)


def _split_messages(messages: list[LLMMessage]) -> tuple[str, str]:
    system_parts: list[str] = []
    conv_parts: list[str] = []
    for msg in messages:
        role = msg.role.strip().upper()
        body = msg.content.strip()
        if not body:
            continue
        if role == "SYSTEM":
            system_parts.append(body)
        elif role == "ASSISTANT":
            conv_parts.append(f"[PREVIOUS ASSISTANT OUTPUT]\n{body}")
        else:
            conv_parts.append(f"[USER REQUEST]\n{body}")
    return "\n\n".join(system_parts), "\n\n".join(conv_parts)


def _probe_version(executable: Path, env: dict[str, str]) -> str:
    try:
        res = subprocess.run(
            [str(executable), "--version"],
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=10,
            check=False,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except (OSError, subprocess.SubprocessError) as exc:
        raise ProviderError(f"Versione Codex non verificabile: {exc}", retryable=False) from exc
    match = _VERSION_RE.fullmatch(res.stdout or "")
    if res.returncode != 0 or not match:
        raise ProviderError("Output `--version` di Codex non valido.", retryable=False)
    return match.group(1)


def probe_codex_runtime(
    timeout: float = 15.0,
    *,
    executable: Path | None = None,
    command_override: list[str] | None = None,
    env_override: dict[str, str] | None = None,
) -> CodexRuntimeStatus:
    """Inspect local Codex CLI availability, ChatGPT sign-in, included quota, and models."""
    try:
        check_no_nested_codex()
    except ProviderError as exc:
        return CodexRuntimeStatus(
            available=False,
            ready=False,
            executable=None,
            version="",
            account_type="",
            plan_type="",
            included_only=False,
            models=(),
            quota_summary="",
            detail=str(exc),
            blocker=str(exc),
        )

    exe = executable or find_codex_executable()
    if command_override is None and (exe is None or not exe.is_file()):
        msg = "Codex CLI non trovata (installa `@openai/codex` e accedi con ChatGPT)."
        return CodexRuntimeStatus(
            available=False,
            ready=False,
            executable=None,
            version="",
            account_type="",
            plan_type="",
            included_only=False,
            models=(),
            quota_summary="",
            detail=msg,
            blocker=msg,
        )

    env = env_override if env_override is not None else clean_codex_env()
    version = ""
    if command_override is None and exe is not None:
        try:
            version = _probe_version(exe, env)
        except ProviderError as exc:
            return CodexRuntimeStatus(
                available=True,
                ready=False,
                executable=exe,
                version="",
                account_type="",
                plan_type="",
                included_only=False,
                models=(),
                quota_summary="",
                detail=str(exc),
                blocker=str(exc),
            )

    cmd = command_override if command_override is not None else _codex_app_server_command(exe)  # type: ignore[arg-type]
    deadline = time.monotonic() + timeout
    try:
        with _CodexAppServer(cmd, env=env, timeout=timeout) as client:
            client.request(
                "initialize",
                {"clientInfo": {"name": "excelguard-assistant", "version": "0.6.0"}},
                deadline,
            )
            client.send({"method": "initialized"})
            acct_resp = client.request("account/read", {"refreshToken": False}, deadline)
            rate_resp = client.request("account/rateLimits/read", {}, deadline)
            acct_type, plan_type, included_only, quota_summary = _validate_chatgpt_entitlement(
                acct_resp, rate_resp
            )

            models: list[str] = []
            cursor: str | None = None
            for _ in range(5):
                page = client.request(
                    "model/list",
                    {"limit": 50, "cursor": cursor, "includeHidden": False},
                    deadline,
                )
                for item in page.get("data") or []:
                    if not item.get("hidden") and isinstance(item.get("model"), str):
                        models.append(item["model"])
                cursor = page.get("nextCursor")
                if not cursor:
                    break

        if not models:
            msg = "Nessun modello Codex disponibile per l'account corrente."
            return CodexRuntimeStatus(
                available=True,
                ready=False,
                executable=exe,
                version=version,
                account_type=acct_type,
                plan_type=plan_type,
                included_only=included_only,
                models=(),
                quota_summary=quota_summary,
                detail=msg,
                blocker=msg,
            )
        plan_label = f" ({plan_type})" if plan_type else ""
        detail = f"Codex {version or 'CLI'} · ChatGPT{plan_label} · {quota_summary}"
        return CodexRuntimeStatus(
            available=True,
            ready=True,
            executable=exe,
            version=version,
            account_type=acct_type,
            plan_type=plan_type,
            included_only=included_only,
            models=tuple(models),
            quota_summary=quota_summary,
            detail=detail,
            blocker=None,
        )
    except ProviderError as exc:
        return CodexRuntimeStatus(
            available=True,
            ready=False,
            executable=exe,
            version=version,
            account_type="",
            plan_type="",
            included_only=False,
            models=(),
            quota_summary="",
            detail=str(exc),
            blocker=str(exc),
        )


def codex_chat_completion(
    config: LLMConfig,
    messages: list[LLMMessage],
    *,
    command_override: list[str] | None = None,
    env_override: dict[str, str] | None = None,
) -> LLMResult:
    """Execute one bounded, read-only, zero-extra-charge Codex App Server turn."""
    check_no_nested_codex()

    exe = None if command_override is not None else find_codex_executable()
    if command_override is None and (exe is None or not exe.is_file()):
        raise ProviderError(
            "Codex CLI non trovata. Installa `@openai/codex` e accedi con ChatGPT.",
            retryable=False,
        )

    env = env_override if env_override is not None else clean_codex_env()
    cmd = command_override if command_override is not None else _codex_app_server_command(exe)  # type: ignore[arg-type]
    started = time.perf_counter()
    deadline = time.monotonic() + config.timeout_seconds

    with _CodexAppServer(cmd, env=env, timeout=config.timeout_seconds) as client:
        client.request(
            "initialize",
            {"clientInfo": {"name": "excelguard-assistant", "version": "0.6.0"}},
            deadline,
        )
        client.send({"method": "initialized"})
        acct_resp = client.request("account/read", {"refreshToken": False}, deadline)
        rate_resp = client.request("account/rateLimits/read", {}, deadline)
        _validate_chatgpt_entitlement(acct_resp, rate_resp)

        developer_instructions, prompt = _split_messages(messages)
        thread_params: dict[str, Any] = {
            "cwd": str(Path(client._tmpdir.name)),  # type: ignore[union-attr]
            "sandbox": "read-only",
            "approvalPolicy": "never",
            "approvalsReviewer": "user",
            "ephemeral": True,
        }
        if developer_instructions:
            thread_params["developerInstructions"] = developer_instructions
        if config.model.strip():
            thread_params["model"] = config.model.strip()

        thread_res = client.request("thread/start", thread_params, deadline)
        sandbox_obj = thread_res.get("sandbox") or {}
        sandbox_type = sandbox_obj.get("type")
        if (
            thread_res.get("approvalPolicy") != "never"
            or thread_res.get("approvalsReviewer") != "user"
            or sandbox_type != "readOnly"
            or sandbox_obj.get("networkAccess", False) is not False
            or thread_res.get("modelProvider") != "openai"
        ):
            raise ProviderError(
                "Policy di sicurezza effettiva Codex non confermata (sandbox/provider non valido).",
                retryable=False,
            )
        thread_id = (thread_res.get("thread") or {}).get("id")
        if not isinstance(thread_id, str) or not thread_id:
            raise ProviderError(
                "Codex thread/start non ha restituito un thread ID valido.", retryable=False
            )

        raw_text = client.run_turn(thread_id, prompt, deadline)

    elapsed = time.perf_counter() - started
    cleaned = strip_thinking_tags(raw_text)
    if not cleaned:
        raise ProviderError("Codex ha restituito una risposta vuota.", retryable=True)
    return LLMResult(
        text=cleaned,
        provider=ProviderKind.CODEX,
        model=config.model,
        elapsed_seconds=elapsed,
        prompt_tokens=0,
        completion_tokens=0,
        finish_reason="stop",
    )
