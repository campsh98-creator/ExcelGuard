"""Offline tests for the local Codex App Server backend adapter."""

from __future__ import annotations

import sys
from pathlib import Path

import pytest

from excelguard.copilot.codex_provider import (
    clean_codex_env,
    codex_chat_completion,
    probe_codex_runtime,
)
from excelguard.copilot.llm_providers import (
    LLMConfig,
    LLMMessage,
    ProviderError,
    ProviderKind,
    is_external_provider,
    save_provider_api_key,
)
from excelguard.copilot.privacy import PrivacyError

_FAKE_SERVER_CODE = r"""
import json
import os
import sys

scenario = sys.argv[1]

for raw in sys.stdin:
    line = raw.strip()
    if not line:
        continue
    msg = json.loads(line)
    method = msg.get("method")
    rid = msg.get("id")
    params = msg.get("params") or {}

    if method == "initialize":
        resp = {"id": rid, "result": {"userAgent": "fake-codex/0.171.0"}}
        sys.stdout.write(json.dumps(resp) + "\n")
        sys.stdout.flush()
    elif method == "account/read":
        if scenario == "api_key_account":
            acct = {"type": "apiKey"}
        else:
            acct = {"type": "chatgpt", "planType": "plus"}
        sys.stdout.write(json.dumps({"id": rid, "result": {"account": acct}}) + "\n")
        sys.stdout.flush()
    elif method == "account/rateLimits/read":
        if scenario == "paid_credits":
            rl = {
                "primary": {"usedPercent": 10},
                "credits": {"hasCredits": True, "unlimited": False},
            }
        elif scenario == "exhausted":
            rl = {
                "primary": {"usedPercent": 100},
                "credits": {"hasCredits": False, "unlimited": False},
            }
        else:
            rl = {
                "primary": {"usedPercent": 15, "windowDurationMins": 300},
                "secondary": {"usedPercent": 40, "windowDurationMins": 10080},
                "credits": {"hasCredits": False, "unlimited": False},
            }
        sys.stdout.write(json.dumps({"id": rid, "result": {"rateLimits": rl}}) + "\n")
        sys.stdout.flush()
    elif method == "model/list":
        sys.stdout.write(
            json.dumps(
                {
                    "id": rid,
                    "result": {
                        "data": [
                            {"model": "gpt-6.2-sol", "hidden": False},
                            {"model": "gpt-hidden", "hidden": True},
                        ],
                        "nextCursor": None,
                    },
                }
            ) + "\n"
        )
        sys.stdout.flush()
    elif method == "thread/start":
        if scenario == "bad_policy":
            result = {
                "thread": {"id": "thr-1"},
                "approvalPolicy": "on-request",
                "approvalsReviewer": "user",
                "sandbox": {"type": "workspaceWrite"},
                "modelProvider": "openai",
            }
        elif scenario == "network_policy":
            result = {
                "thread": {"id": "thr-1"},
                "approvalPolicy": "never",
                "approvalsReviewer": "user",
                "sandbox": {"type": "readOnly", "networkAccess": True},
                "modelProvider": "openai",
            }
        else:
            dev_ok = params.get("developerInstructions")
            result = {
                "thread": {"id": "thr-1"},
                "approvalPolicy": "never",
                "approvalsReviewer": "user",
                "sandbox": {"type": "readOnly", "networkAccess": False},
                "modelProvider": "openai",
                "_dev_seen": bool(dev_ok),
            }
        sys.stdout.write(json.dumps({"id": rid, "result": result}) + "\n")
        sys.stdout.flush()
    elif method == "turn/start":
        sys.stdout.write(json.dumps({"id": rid, "result": {"turn": {"id": "turn-1"}}}) + "\n")
        sys.stdout.flush()
        if scenario == "transient_error":
            ev = {
                "method": "turn/completed",
                "params": {
                    "threadId": "thr-1",
                    "turn": {
                        "id": "turn-1",
                        "status": "failed",
                        "error": {
                            "message": "rate limit C:\\Users\\alice\\secret",
                            "codexErrorInfo": "rateLimitExceeded",
                        },
                    },
                },
            }
            sys.stdout.write(json.dumps(ev) + "\n")
            sys.stdout.flush()
        elif scenario == "approval_request":
            sys.stdout.write(
                json.dumps(
                    {
                        "id": "srv-1",
                        "method": "item/commandExecution/requestApproval",
                        "params": {"command": "whoami"},
                    }
                ) + "\n"
            )
            sys.stdout.flush()
        elif scenario == "env_check":
            leaked = {
                "OPENAI_API_KEY": os.environ.get("OPENAI_API_KEY"),
                "GROQ_API_KEY": os.environ.get("GROQ_API_KEY"),
            }
            text = f"ENV_JSON:{json.dumps(leaked)}"
            sys.stdout.write(
                json.dumps(
                    {
                        "method": "turn/completed",
                        "params": {
                            "threadId": "thr-1",
                            "turn": {
                                "id": "turn-1",
                                "status": "completed",
                                "items": [{"type": "agentMessage", "text": text}],
                            },
                        },
                    }
                ) + "\n"
            )
            sys.stdout.flush()
        else:
            delta_ev = {
                "method": "item/agentMessage/delta",
                "params": {
                    "threadId": "thr-1",
                    "turnId": "turn-1",
                    "delta": "Fatto.\n```python\n",
                },
            }
            sys.stdout.write(json.dumps(delta_ev) + "\n")
            done_text = (
                "Fatto.\n```python\nwb = openpyxl.Workbook()\nwb.save(OUTPUT_PATH)\n```"
            )
            done_ev = {
                "method": "turn/completed",
                "params": {
                    "threadId": "thr-1",
                    "turn": {
                        "id": "turn-1",
                        "status": "completed",
                        "items": [{"type": "agentMessage", "text": done_text}],
                    },
                },
            }
            sys.stdout.write(json.dumps(done_ev) + "\n")
            sys.stdout.flush()
"""


def _write_fake_server(tmp_path: Path, scenario: str) -> list[str]:
    script = tmp_path / "fake_codex_server.py"
    script.write_text(_FAKE_SERVER_CODE, encoding="utf-8")
    return [sys.executable, "-u", str(script), scenario]


def test_codex_is_external_for_privacy_shield_and_requires_no_api_key():
    assert is_external_provider(ProviderKind.CODEX) is True
    with pytest.raises(PrivacyError):
        save_provider_api_key(ProviderKind.CODEX, "sk-anything")


def test_codex_blocks_nested_sessions_and_strips_api_keys(monkeypatch, tmp_path):
    monkeypatch.setenv("OPENAI_API_KEY", "dummy-openai-key-test")
    monkeypatch.setenv("GROQ_API_KEY", "dummy-groq-key-test")
    cleaned = clean_codex_env()
    assert "OPENAI_API_KEY" not in cleaned
    assert "GROQ_API_KEY" not in cleaned

    monkeypatch.setenv("CODEX_THREAD_ID", "nested-thread-123")
    with pytest.raises(ProviderError, match="annidata"):
        codex_chat_completion(
            LLMConfig(ProviderKind.CODEX, "gpt-6.2-sol"),
            [LLMMessage("user", "Ciao")],
            command_override=_write_fake_server(tmp_path, "ok"),
        )
    status = probe_codex_runtime(command_override=_write_fake_server(tmp_path, "ok"))
    assert status.ready is False
    assert "annidata" in status.detail


def test_codex_rejects_api_key_account_paid_credits_and_exhausted_quota(monkeypatch, tmp_path):
    for var in ("CODEX_THREAD_ID", "CODEX_SESSION_ID", "CODEX_SANDBOX", "CODEX_PERMISSION_PROFILE"):
        monkeypatch.delenv(var, raising=False)

    for scenario, expected in (
        ("api_key_account", "ChatGPT"),
        ("paid_credits", "addebiti"),
        ("exhausted", "esaurita"),
        ("bad_policy", "Policy"),
        ("network_policy", "Policy"),
        ("approval_request", "non autorizzata"),
    ):
        cmd = _write_fake_server(tmp_path, scenario)
        with pytest.raises(ProviderError, match=expected):
            codex_chat_completion(
                LLMConfig(ProviderKind.CODEX, "gpt-6.2-sol", timeout_seconds=15.0),
                [LLMMessage("user", "Genera foglio")],
                command_override=cmd,
                env_override=clean_codex_env(),
            )

    # Transient Codex error sets retryable=True and sanitizes Windows paths
    with pytest.raises(ProviderError) as exc_info:
        codex_chat_completion(
            LLMConfig(ProviderKind.CODEX, "gpt-6.2-sol", timeout_seconds=15.0),
            [LLMMessage("user", "Genera foglio")],
            command_override=_write_fake_server(tmp_path, "transient_error"),
            env_override=clean_codex_env(),
        )
    assert exc_info.value.retryable is True
    assert "alice" not in str(exc_info.value)


def test_codex_probe_and_completion_succeed_with_clean_env(monkeypatch, tmp_path):
    for var in ("CODEX_THREAD_ID", "CODEX_SESSION_ID", "CODEX_SANDBOX", "CODEX_PERMISSION_PROFILE"):
        monkeypatch.delenv(var, raising=False)
    monkeypatch.setenv("OPENAI_API_KEY", "dummy-openai-key-env-strip")
    monkeypatch.setenv("GROQ_API_KEY", "dummy-groq-key-env-strip")

    status = probe_codex_runtime(
        command_override=_write_fake_server(tmp_path, "ok"),
        env_override=clean_codex_env(),
    )
    assert status.ready is True
    assert status.included_only is True
    assert status.account_type == "chatgpt"
    assert status.plan_type == "plus"
    assert status.models == ("gpt-6.2-sol",)

    res_env = codex_chat_completion(
        LLMConfig(ProviderKind.CODEX, "gpt-6.2-sol", timeout_seconds=15.0),
        [LLMMessage("user", "Verifica env")],
        command_override=_write_fake_server(tmp_path, "env_check"),
        env_override=clean_codex_env(),
    )
    assert res_env.provider == ProviderKind.CODEX
    assert '"OPENAI_API_KEY": null' in res_env.text
    assert '"GROQ_API_KEY": null' in res_env.text

    res_ok = codex_chat_completion(
        LLMConfig(ProviderKind.CODEX, "gpt-6.2-sol", timeout_seconds=15.0),
        [LLMMessage("system", "Sei ExcelGuard"), LLMMessage("user", "Crea workbook")],
        command_override=_write_fake_server(tmp_path, "ok"),
        env_override=clean_codex_env(),
    )
    assert res_ok.provider == ProviderKind.CODEX
    assert "```python" in res_ok.text
