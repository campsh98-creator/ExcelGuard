"""Tests for optional localhost-only local LLM (Ollama) integration."""

from __future__ import annotations

import datetime as dt
import io
import json
from pathlib import Path

import openpyxl
import pytest

from excelguard.copilot import local_llm
from excelguard.copilot.local_llm import detect_local_llm, interpret_with_local_llm
from excelguard.copilot.models import OperationType
from excelguard.copilot.profiler import profile_workbook


def _make_wb(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Categoria", "Data", "Quantita"])
    ws.append(["Nuova Apertura", dt.date(2025, 1, 5), 3])
    wb.save(path)
    wb.close()
    return path


def test_blocks_non_loopback_urls(tmp_path: Path) -> None:
    prof = profile_workbook(_make_wb(tmp_path / "llm.xlsx"))
    with pytest.raises(ValueError, match="loopback"):
        interpret_with_local_llm(
            "Filtra Nuova Apertura",
            [prof],
            model="qwen3-coder:30b",
            base_url="https://api.openai.com/v1",
        )


def test_detect_local_llm_no_probe_makes_zero_network_calls(monkeypatch) -> None:
    monkeypatch.setattr("shutil.which", lambda _name: None)
    status = detect_local_llm(probe_server=False)
    assert status.available is False
    assert status.runtime == "none"


def test_interpret_with_mocked_localhost_ollama_validates_plan(tmp_path: Path, monkeypatch) -> None:
    prof = profile_workbook(_make_wb(tmp_path / "llm2.xlsx"))

    fake_plan = {
        "mode": "new_workbook",
        "language": "it",
        "operations": [
            {
                "op": "FILTER_ROWS",
                "params": {
                    "rules": [
                        {
                            "kind": "category_include",
                            "column": "Categoria",
                            "values": ["Nuova Apertura"],
                        }
                    ]
                },
                "description": "Filtra Nuova Apertura",
            },
            {
                "op": "CREATE_SHEET",
                "params": {"sheet_name": "Record_Filtrati", "dataset": "main", "formatted": True},
                "description": "Foglio output",
            },
        ],
        "ambiguities": [],
        "unsupported_requests": [],
    }

    class _FakeResp(io.BytesIO):
        def __enter__(self):
            return self

        def __exit__(self, *_args):
            return False

    def fake_urlopen(req, timeout=20.0):  # noqa: ARG001
        payload = {"message": {"content": json.dumps(fake_plan)}}
        return _FakeResp(json.dumps(payload).encode("utf-8"))

    monkeypatch.setattr(local_llm._LOCAL_OPENER, "open", fake_urlopen)

    plan = interpret_with_local_llm(
        "Filtra solo Nuova Apertura",
        [prof],
        model="qwen3-coder:30b",
    )
    assert plan.interpretation_source == "local_llm:qwen3-coder:30b"
    assert not plan.has_blocking_ambiguities
    assert plan.operations[0].op == OperationType.FILTER_ROWS


def test_interpret_rejects_unsafe_expression_from_llm(tmp_path: Path, monkeypatch) -> None:
    prof = profile_workbook(_make_wb(tmp_path / "llm_bad.xlsx"))

    bad_plan = {
        "mode": "new_workbook",
        "language": "en",
        "operations": [
            {
                "op": "CALCULATE_COLUMN",
                "params": {
                    "target_column": "Pwn",
                    "formula_type": "expression",
                    "expression": "__import__('os').system('whoami')",
                },
                "description": "Unsafe",
            }
        ],
        "ambiguities": [],
        "unsupported_requests": [],
    }

    class _FakeResp(io.BytesIO):
        def __enter__(self):
            return self

        def __exit__(self, *_args):
            return False

    monkeypatch.setattr(
        local_llm._LOCAL_OPENER,
        "open",
        lambda req, timeout=20.0: _FakeResp(  # noqa: ARG005
            json.dumps({"message": {"content": json.dumps(bad_plan)}}).encode("utf-8")
        ),
    )

    plan = interpret_with_local_llm("Compute Pwn", [prof], model="gpt-oss:20b")
    assert plan.has_blocking_ambiguities
