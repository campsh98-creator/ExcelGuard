"""Tkinter desktop GUI end-to-end tests for ExcelGuard v0.6 AI Excel Assistant."""

from __future__ import annotations

import datetime as dt
import json
import os
import re
import time
import tkinter as tk
from pathlib import Path
from tkinter import messagebox

import pytest
from openpyxl import Workbook, load_workbook

from excelguard.copilot import assistant
from excelguard.copilot.assistant_tab import _PROVIDER_CODEX, _PROVIDER_GROQ, _PROVIDER_OLLAMA
from excelguard.copilot.llm_providers import (
    DEFAULT_OLLAMA_MODEL,
    LLMResult,
    ProviderError,
    ProviderKind,
)
from excelguard.gui import ExcelGuardApp
from excelguard.models import WorkbookStatus


def _widget_named(root: tk.Misc, name: str) -> tk.Misc | None:
    for child in root.winfo_children():
        if child.winfo_name() == name:
            return child
        found = _widget_named(child, name)
        if found is not None:
            return found
    return None


def _until(root: tk.Misc, predicate, timeout: float = 20.0) -> None:
    deadline = time.perf_counter() + timeout
    while not predicate():
        if time.perf_counter() >= deadline:
            raise TimeoutError("Timed out waiting for Tkinter assistant operation.")
        root.update_idletasks()
        root.update()
        time.sleep(0.03)
    root.update_idletasks()
    root.update()


def _make_orders_book(path: Path, extra_row: bool = False) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Ordini"
    ws.append(["Ordine", "Cliente", "Data", "Importo"])
    ws.append(["O-01", "Alfa", dt.datetime(2027, 2, 10), 100])
    ws.append(["O-02", "Beta", dt.datetime(2027, 3, 12), 250])
    if extra_row:
        ws.append(["O-03", "Gamma", dt.datetime(2027, 4, 15), 150])
    wb.save(path)
    wb.close()
    return path


@pytest.mark.gui
def test_assistant_gui_mock_recovery_and_workflow_reuse(tmp_path, monkeypatch):
    src1 = _make_orders_book(tmp_path / "ordini_1.xlsx", extra_row=False)
    src2 = _make_orders_book(tmp_path / "ordini_2.xlsx", extra_row=True)
    orig1 = src1.read_bytes()
    orig2 = src2.read_bytes()

    llm_calls = 0

    def fake_chat(config, messages):
        nonlocal llm_calls
        llm_calls += 1
        if llm_calls == 1:
            return LLMResult(
                "Primo tentativo.\n```python\n"
                "headers, rows = eg.read_table(INPUT_PATHS[0], sheet_name='Ordini')\n"
                "x = rows[0]['ColonnaInesistente']\n"
                "```",
                ProviderKind.OLLAMA,
                config.model,
                0.1,
                80,
                40,
            )
        if llm_calls == 2:
            assert "KeyError" in messages[-1].content
            return LLMResult(
                "Ho creato il riepilogo ordinato degli ordini.\n```python\n"
                "headers, rows = eg.read_table(INPUT_PATHS[0], sheet_name='Ordini')\n"
                "wb = openpyxl.Workbook()\n"
                "wb.remove(wb.active)\n"
                "eg.write_table(wb, 'Riepilogo', headers, rows)\n"
                "wb.save(OUTPUT_PATH)\n"
                "```",
                ProviderKind.OLLAMA,
                config.model,
                0.1,
                90,
                50,
            )
        return LLMResult(
            "VERDICT: PASS\nTutto verificato.", ProviderKind.OLLAMA, config.model, 0.1, 60, 15
        )

    monkeypatch.setattr(assistant, "chat_completion", fake_chat)

    alerts: list[str] = []
    monkeypatch.setattr(messagebox, "showerror", lambda _t, m, **_kw: alerts.append(m))
    monkeypatch.setattr(messagebox, "showwarning", lambda _t, m, **_kw: alerts.append(m))

    root = tk.Tk()
    root.withdraw()
    try:
        app = ExcelGuardApp(root)
        app.workspace_notebook.select(app.tab_assistant_ws)
        ui = app.assistant
        ui.workflows_dir = tmp_path / "wf"
        ui.set_output_dir(tmp_path / "out")
        ui.provider_var.set(_PROVIDER_OLLAMA)
        ui._on_provider_changed()
        ui.set_workbooks([src1])
        ui.set_instruction_text("Esporta tutti gli ordini nel foglio Riepilogo formattato.")

        ui.btn_run.invoke()
        _until(root, lambda: (ui.pump_events(), not ui.is_busy)[1], timeout=30.0)

        assert not alerts, alerts
        assert ui.last_result is not None
        assert ui.last_result.status == WorkbookStatus.VALIDATO
        assert len(ui.last_result.attempts) == 2
        assert llm_calls == 3
        assert ui.kpi_vars["validation"].get() == "VALIDATO"
        assert ui.kpi_vars["sheets"].get() == "1"
        assert len(ui.tree_preview.get_children()) == 2
        assert src1.read_bytes() == orig1

        ui.copy_sanitized_diagnostics()
        diag_json = json.loads(root.clipboard_get())
        assert diag_json["status"] == "VALIDATO"

        wf_path = ui.save_current_workflow("ordini_riepilogo")
        assert wf_path is not None and wf_path.exists()

        # A reused workflow runs locally, with its changed inputs flagged for review.
        ui.set_workbooks([src2])
        ui.load_workflow_by_path(wf_path)
        ui.btn_run.invoke()
        _until(root, lambda: (ui.pump_events(), not ui.is_busy)[1], timeout=30.0)

        assert ui.last_result.status == WorkbookStatus.DA_VERIFICARE
        assert ui.kpi_vars["validation"].get() == "DA_VERIFICARE"
        assert ui.last_result.from_cache is True
        assert llm_calls == 3
        assert src2.read_bytes() == orig2
        wb2 = load_workbook(ui.last_result.output_path, data_only=True)
        try:
            assert len(list(wb2["Riepilogo"].iter_rows(values_only=True))) == 4
        finally:
            wb2.close()
    finally:
        root.destroy()


@pytest.mark.gui
def test_assistant_gui_live_groq_multisheet(tmp_path, monkeypatch):
    if os.getenv("EXCELGUARD_TEST_V06_LIVE") != "1":
        pytest.skip("Enable EXCELGUARD_TEST_V06_LIVE=1 for live Groq desktop E2E.")
    from scripts.benchmark_v06 import INSTRUCTIONS, prepare_inputs, verify_oracle

    sources = prepare_inputs("multisheet_lookup", tmp_path / "in")
    orig_bytes = [p.read_bytes() for p in sources]
    instr_doc = tmp_path / "istruzioni.txt"
    instr_doc.write_text(INSTRUCTIONS["multisheet_lookup"], encoding="utf-8")

    alerts: list[str] = []
    monkeypatch.setattr(messagebox, "showerror", lambda _t, m, **_kw: alerts.append(m))
    monkeypatch.setattr(messagebox, "showwarning", lambda _t, m, **_kw: alerts.append(m))

    root = tk.Tk()
    seen_payloads: list[str] = []
    try:
        app = ExcelGuardApp(root)
        app.workspace_notebook.select(app.tab_assistant_ws)
        ui = app.assistant
        ui.workflows_dir = tmp_path / "wf"
        ui.set_output_dir(tmp_path / "out")
        ui.provider_var.set(_PROVIDER_GROQ)
        ui._on_provider_changed()
        ui.set_workbooks(sources)
        assert ui.attach_instruction_document(instr_doc)

        def accept_consent():
            dlg = _widget_named(root, "assistant_online_consent")
            if dlg is None:
                alerts.append("Consent dialog did not open.")
                return
            payload_widget = _widget_named(dlg, "payload")
            payload_text = payload_widget.get("1.0", "end-1c")
            for raw_marker in ("Ordini", "Listino", "Widget-A", "Prezzo_Unitario", "ORD-01"):
                if re.search(rf"(?<!\w){re.escape(raw_marker)}(?!\w)", payload_text):
                    alerts.append(f"Unmasked marker leaked in payload: {raw_marker}")
            seen_payloads.append(payload_text)
            _widget_named(dlg, "approve").invoke()

        orig_consent = ui._show_online_consent

        def watch_consent(summary, payload):
            root.after(40, accept_consent)
            return orig_consent(summary, payload)

        monkeypatch.setattr(ui, "_show_online_consent", watch_consent)

        ui.btn_run.invoke()
        _until(root, lambda: (ui.pump_events(), not ui.is_busy)[1], timeout=120.0)

        assert not alerts, alerts
        assert len(seen_payloads) == 1
        assert ui.last_result is not None
        assert ui.last_result.status == WorkbookStatus.VALIDATO, ui.diagnostics()
        assert ui.last_result.used_com is True
        oracle = verify_oracle(
            "multisheet_lookup", ui.last_result.output_path, sources, orig_bytes
        )
        assert not oracle, oracle

        ui.copy_sanitized_diagnostics()
        diag_text = root.clipboard_get()
        assert json.loads(diag_text)["status"] == "VALIDATO"
        Path("output_test/v06").mkdir(parents=True, exist_ok=True)
        Path("output_test/v06/live_groq_desktop_diag.json").write_text(
            diag_text, encoding="utf-8"
        )

        # Second run reuses verified cache with 0 LLM tokens and no consent dialog
        ui.btn_run.invoke()
        _until(root, lambda: (ui.pump_events(), not ui.is_busy)[1], timeout=45.0)
        assert ui.last_result.from_cache is True
        assert ui.last_result.total_prompt_tokens == 0
    finally:
        root.destroy()


@pytest.mark.gui
def test_assistant_gui_live_ollama(tmp_path, monkeypatch):
    if os.getenv("EXCELGUARD_TEST_V06_OLLAMA") != "1":
        pytest.skip("Enable EXCELGUARD_TEST_V06_OLLAMA=1 for live Ollama desktop E2E.")
    from scripts.benchmark_v06 import INSTRUCTIONS, prepare_inputs, verify_oracle

    sources = prepare_inputs("multi_workbook_reconcile", tmp_path / "in")
    orig_bytes = [p.read_bytes() for p in sources]
    alerts: list[str] = []
    monkeypatch.setattr(messagebox, "showerror", lambda _t, m, **_kw: alerts.append(m))
    monkeypatch.setattr(messagebox, "showwarning", lambda _t, m, **_kw: alerts.append(m))

    root = tk.Tk()
    try:
        app = ExcelGuardApp(root)
        app.workspace_notebook.select(app.tab_assistant_ws)
        ui = app.assistant
        ui.workflows_dir = tmp_path / "wf"
        ui.set_output_dir(tmp_path / "out")
        ui.provider_var.set(_PROVIDER_OLLAMA)
        ui._on_provider_changed()
        ui.model_var.set(DEFAULT_OLLAMA_MODEL)
        ui.set_workbooks(sources)
        ui.set_instruction_text(INSTRUCTIONS["multi_workbook_reconcile"])

        ui.btn_run.invoke()
        _until(root, lambda: (ui.pump_events(), not ui.is_busy)[1], timeout=600.0)

        assert not alerts, alerts
        assert ui.last_result is not None
        assert ui.last_result.status == WorkbookStatus.VALIDATO, ui.diagnostics()
        oracle = verify_oracle(
            "multi_workbook_reconcile", ui.last_result.output_path, sources, orig_bytes
        )
        assert not oracle, oracle
    finally:
        root.destroy()


@pytest.mark.gui
def test_assistant_gui_failed_run_never_shows_validato_and_codex_keeps_privacy(
    tmp_path, monkeypatch
):
    src = _make_orders_book(tmp_path / "ordini.xlsx")
    valid_code = (
        "Ok.\n```python\n"
        "wb = openpyxl.Workbook()\n"
        "ws = wb.active\n"
        "ws.title = 'Riepilogo'\n"
        "ws.append(['A'])\n"
        "ws.append([1])\n"
        "wb.save(OUTPUT_PATH)\n"
        "```"
    )
    call_idx = 0

    def fake_chat(config, _messages):
        nonlocal call_idx
        call_idx += 1
        if call_idx == 1:
            return LLMResult(valid_code, ProviderKind.OLLAMA, config.model, 0.1, 10, 10)
        raise ProviderError("HTTP 413 payload troppo grande", status_code=413, retryable=False)

    monkeypatch.setattr(assistant, "chat_completion", fake_chat)
    alerts: list[str] = []
    monkeypatch.setattr(messagebox, "showerror", lambda _t, m, **_kw: alerts.append(m))
    monkeypatch.setattr(messagebox, "showwarning", lambda _t, m, **_kw: alerts.append(m))

    root = tk.Tk()
    root.withdraw()
    try:
        app = ExcelGuardApp(root)
        app.workspace_notebook.select(app.tab_assistant_ws)
        ui = app.assistant
        ui.workflows_dir = tmp_path / "wf"
        ui.set_output_dir(tmp_path / "out")

        # Selecting Codex keeps privacy controls enabled
        ui.provider_var.set(_PROVIDER_CODEX)
        ui._on_provider_changed()
        assert str(ui.combo_disclosure.cget("state")) == "readonly"
        assert str(ui.chk_sample.cget("state")) == "normal"

        # Simulate failed semantic verification + 413 under Ollama (no consent dialog needed)
        ui.provider_var.set(_PROVIDER_OLLAMA)
        ui._on_provider_changed()
        ui.set_workbooks([src])
        ui.set_instruction_text("Crea un riepilogo.")
        ui.btn_run.invoke()
        _until(root, lambda: (ui.pump_events(), not ui.is_busy)[1], timeout=20.0)

        assert not alerts, alerts
        assert ui.last_result is not None
        assert ui.last_result.status == WorkbookStatus.DA_VERIFICARE
        assert ui.kpi_vars["validation"].get() == "DA_VERIFICARE"
        assert "VALIDATO" not in ui.status_var.get()
        assert "con successo" not in ui.summary_text.get("1.0", "end-1c").lower()
    finally:
        root.destroy()


@pytest.mark.gui
def test_assistant_gui_live_codex(tmp_path, monkeypatch):
    if os.getenv("EXCELGUARD_TEST_V06_CODEX") != "1":
        pytest.skip("Enable EXCELGUARD_TEST_V06_CODEX=1 for live Codex desktop E2E.")
    from scripts.benchmark_v06 import INSTRUCTIONS, prepare_inputs, verify_oracle

    sources = prepare_inputs("multi_workbook_reconcile", tmp_path / "in")
    orig_bytes = [p.read_bytes() for p in sources]
    alerts: list[str] = []
    monkeypatch.setattr(messagebox, "showerror", lambda _t, m, **_kw: alerts.append(m))
    monkeypatch.setattr(messagebox, "showwarning", lambda _t, m, **_kw: alerts.append(m))

    root = tk.Tk()
    seen_payloads: list[str] = []
    try:
        app = ExcelGuardApp(root)
        app.workspace_notebook.select(app.tab_assistant_ws)
        ui = app.assistant
        ui.workflows_dir = tmp_path / "wf"
        ui.set_output_dir(tmp_path / "out")
        ui.provider_var.set(_PROVIDER_CODEX)
        ui._on_provider_changed()
        status_text = ui.refresh_provider_status(probe=True)
        assert "ChatGPT" in status_text, status_text

        ui.set_workbooks(sources)
        ui.set_instruction_text(INSTRUCTIONS["multi_workbook_reconcile"])

        def accept_consent():
            dlg = _widget_named(root, "assistant_online_consent")
            if dlg is None:
                alerts.append("Consent dialog did not open.")
                return
            payload_widget = _widget_named(dlg, "payload")
            payload_text = payload_widget.get("1.0", "end-1c")
            for raw_marker in (
                "Budget",
                "Consuntivo",
                "Centro_Costo",
                "Responsabile",
                "Rossi",
                "Bianchi",
                "Verdi",
            ):
                if re.search(rf"(?<!\w){re.escape(raw_marker)}(?!\w)", payload_text):
                    alerts.append(f"Unmasked marker leaked in payload: {raw_marker}")
            seen_payloads.append(payload_text)
            _widget_named(dlg, "approve").invoke()

        orig_consent = ui._show_online_consent

        def watch_consent(summary, payload):
            root.after(40, accept_consent)
            return orig_consent(summary, payload)

        monkeypatch.setattr(ui, "_show_online_consent", watch_consent)

        ui.btn_run.invoke()
        _until(root, lambda: (ui.pump_events(), not ui.is_busy)[1], timeout=120.0)

        assert not alerts, alerts
        assert len(seen_payloads) == 1
        assert ui.last_result is not None
        assert ui.last_result.status == WorkbookStatus.VALIDATO, ui.diagnostics()
        assert ui.last_result.provider == "codex"
        assert ui.last_result.used_com is True
        oracle = verify_oracle(
            "multi_workbook_reconcile", ui.last_result.output_path, sources, orig_bytes
        )
        assert not oracle, oracle

        # Second run reuses verified cache with 0 LLM calls and no consent dialog
        ui.btn_run.invoke()
        _until(root, lambda: (ui.pump_events(), not ui.is_busy)[1], timeout=45.0)
        assert ui.last_result.from_cache is True
    finally:
        root.destroy()
