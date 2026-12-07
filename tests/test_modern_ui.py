"""PySide6 modern desktop UI tests for ExcelGuard."""

from __future__ import annotations

import datetime as dt
import json
import os
import re
import time
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

PySide6 = pytest.importorskip("PySide6")

from PySide6.QtCore import QModelIndex, Qt  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from excelguard.copilot import assistant  # noqa: E402
from excelguard.copilot.codex_provider import CodexRuntimeStatus  # noqa: E402
from excelguard.copilot.llm_providers import (  # noqa: E402
    DEFAULT_CODEX_MODEL,
    LLMResult,
    ProviderError,
    ProviderKind,
)
from excelguard.copilot.privacy import Disclosure  # noqa: E402
from excelguard.models import WorkbookStatus  # noqa: E402
from excelguard.ui import backend_bridge  # noqa: E402
from excelguard.ui.app import configure_high_dpi, create_application  # noqa: E402
from excelguard.ui.main_window import ExcelGuardModernWindow  # noqa: E402
from excelguard.ui.theme import ThemeMode  # noqa: E402
from excelguard.ui.widgets.consent_dialog import OnlineConsentDialog  # noqa: E402
from excelguard.ui.widgets.settings_dialog import AdvancedSettingsDialog  # noqa: E402


def _qapp() -> QApplication:
    return create_application([])


def _until(app: QApplication, predicate, timeout: float = 15.0) -> None:
    deadline = time.perf_counter() + timeout
    while not predicate():
        if time.perf_counter() >= deadline:
            raise TimeoutError("Timed out waiting for PySide6 UI condition.")
        app.processEvents()
        time.sleep(0.02)
    app.processEvents()


def _make_orders_book(path: Path, extra_row: bool = False) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Ordini"
    ws.append(["Ordine", "Cliente", "Data", "Importo"])
    ws.append(["O-01", "Alfa", dt.datetime(2027, 2, 10), 100])
    ws.append(["O-02", "Beta", dt.datetime(2027, 3, 12), 250])
    ws.append(["Totale", "", "", "=SUM(D2:D3)"])
    if extra_row:
        ws.append(["O-03", "Gamma", dt.datetime(2027, 4, 15), 150])
    wb.save(path)
    wb.close()
    return path


@pytest.mark.ui
def test_theme_toggle_and_persistence(tmp_path: Path) -> None:
    app = _qapp()
    win = ExcelGuardModernWindow(
        default_output_dir=tmp_path / "out",
        workflows_dir=tmp_path / "wf",
    )
    try:
        assert win.prefs.theme == ThemeMode.DARK.value
        win.toggle_theme()
        app.processEvents()
        assert win.prefs.theme == ThemeMode.LIGHT.value

        # Reloading state store preserves Light theme
        win2 = ExcelGuardModernWindow(
            default_output_dir=tmp_path / "out",
            workflows_dir=tmp_path / "wf",
        )
        try:
            assert win2.prefs.theme == ThemeMode.LIGHT.value
        finally:
            win2.close()
    finally:
        win.close()


@pytest.mark.ui
def test_workbook_loading_drop_routing_and_formula_inspector(tmp_path: Path) -> None:
    app = _qapp()
    src = _make_orders_book(tmp_path / "ordini.xlsx")
    doc = tmp_path / "note.txt"
    doc.write_text("Crea un riepilogo ordini con totali.", encoding="utf-8")

    win = ExcelGuardModernWindow(
        default_output_dir=tmp_path / "out",
        workflows_dir=tmp_path / "wf",
    )
    try:
        win.handle_dropped_files([src, doc])
        app.processEvents()

        assert len(win.workbooks) == 1
        assert win.attached_doc_path == doc
        assert win.preview.current_sheet_names() == ["Ordini"]
        assert win.preview.current_row_count() == 4

        # Inspect formula cell D4 (=SUM(D2:D3))
        idx = win.preview._proxy.index(3, 3)
        win.preview.table.setCurrentIndex(idx)
        win.preview._on_current_cell_changed(idx, QModelIndex())
        assert win.preview.lbl_coord.text() == "D4"
        assert "=SUM(D2:D3)" in win.preview.lbl_formula_val.text()

        # Toggle Formulas mode
        win.preview.btn_formulas.click()
        app.processEvents()
        assert win.preview._proxy.data(idx, Qt.ItemDataRole.DisplayRole) == "=SUM(D2:D3)"
    finally:
        win.close()


@pytest.mark.ui
def test_codex_prominence_privacy_and_async_probe(tmp_path: Path, monkeypatch) -> None:
    app = _qapp()
    monkeypatch.setattr(
        backend_bridge,
        "probe_codex_runtime",
        lambda timeout=15.0: CodexRuntimeStatus(
            available=True,
            ready=True,
            executable=Path("C:/codex.exe"),
            version="0.171.0",
            account_type="chatgpt",
            plan_type="plus",
            included_only=True,
            models=("gpt-6.2-sol", "gpt-6.1-sol"),
            quota_summary="5h: 90% residuo, 7d: 60% residuo",
            detail="Codex 0.171.0 · ChatGPT (plus) · 5h: 90% residuo, 7d: 60% residuo",
            blocker=None,
        ),
    )

    win = ExcelGuardModernWindow(
        default_output_dir=tmp_path / "out",
        workflows_dir=tmp_path / "wf",
    )
    try:
        # Codex is first in provider selector and default
        assert win.header.combo_provider.itemData(0) == ProviderKind.CODEX.value
        assert win.header.current_provider() == ProviderKind.CODEX
        assert win.header.current_model() == DEFAULT_CODEX_MODEL
        assert "Shield" in win.header.btn_privacy.text()

        win.probe_active_provider()
        _until(
            app,
            lambda: "5h:" in win.header.btn_auth.text()
            or "Codex" in win.header.btn_auth.toolTip(),
        )
        assert "90%" in win.header.btn_auth.toolTip()
    finally:
        win.close()


@pytest.mark.ui
def test_mock_recovery_diagnostics_and_workflow_reuse(tmp_path: Path, monkeypatch) -> None:
    app = _qapp()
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
            "VERDICT: PASS\nTutto verificato.",
            ProviderKind.OLLAMA,
            config.model,
            0.1,
            60,
            15,
        )

    monkeypatch.setattr(assistant, "chat_completion", fake_chat)

    win = ExcelGuardModernWindow(
        default_output_dir=tmp_path / "out",
        workflows_dir=tmp_path / "wf",
    )
    try:
        win.set_provider(ProviderKind.OLLAMA)
        win.set_workbooks([src1])
        win.chat_panel.composer.set_text(
            "Esporta tutti gli ordini nel foglio Riepilogo formattato."
        )
        assert win.start_run(use_com=False) is True
        _until(app, lambda: not win.is_busy, timeout=20.0)

        assert win.last_result is not None
        assert win.last_result.status == WorkbookStatus.VALIDATO
        assert len(win.last_result.attempts) == 2
        assert llm_calls == 3
        assert src1.read_bytes() == orig1

        cards = win.chat_panel.result_cards()
        assert len(cards) == 1
        card = cards[0]
        assert card.lbl_status.text() == "VALIDATO"
        assert card.btn_open_excel.isEnabled()
        assert card.btn_save_wf.isEnabled()

        # Expand diagnostics drawer and copy sanitized diagnostics
        card.diagnostics.set_expanded(True, animate=False)
        diag_text = card.diagnostics.copy_sanitized_diagnostics()
        assert json.loads(diag_text)["status"] == "VALIDATO"

        # Output preview automatically updated
        assert "Riepilogo" in win.preview.current_sheet_names()

        # Exact cache hit on identical input + instruction -> VALIDATO at 0 LLM calls
        win.chat_panel.composer.set_text(
            "Esporta tutti gli ordini nel foglio Riepilogo formattato."
        )
        assert win.start_run(use_com=False) is True
        _until(app, lambda: not win.is_busy, timeout=20.0)
        assert win.last_result.status == WorkbookStatus.VALIDATO
        assert win.last_result.from_cache is True
        assert llm_calls == 3

        # Save workflow & replay on changed workbook src2 -> 0 LLM calls, flagged DA_VERIFICARE
        wf_path = win.save_current_workflow("ordini_riepilogo")
        assert wf_path is not None and wf_path.exists()

        win.set_workbooks([src2])
        win.load_workflow_by_path(wf_path)
        assert win.start_run(use_com=False) is True
        _until(app, lambda: not win.is_busy, timeout=20.0)

        assert win.last_result.status == WorkbookStatus.DA_VERIFICARE
        assert win.last_result.from_cache is True
        assert llm_calls == 3
        assert src2.read_bytes() == orig2
        replayed_card = win.chat_panel.result_cards()[-1]
        assert replayed_card.lbl_status.text() == "DA_VERIFICARE"
        assert replayed_card.btn_open_excel.isEnabled()
        assert not replayed_card.btn_save_wf.isEnabled()
        wb2 = load_workbook(win.last_result.output_path, data_only=True)
        try:
            assert len(list(wb2["Riepilogo"].iter_rows(values_only=True))) >= 4
        finally:
            wb2.close()
    finally:
        win.close()


@pytest.mark.ui
def test_failed_run_never_shows_validato(tmp_path: Path, monkeypatch) -> None:
    app = _qapp()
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

    win = ExcelGuardModernWindow(
        default_output_dir=tmp_path / "out",
        workflows_dir=tmp_path / "wf",
    )
    try:
        win.set_provider(ProviderKind.OLLAMA)
        win.set_workbooks([src])
        win.chat_panel.composer.set_text("Crea un riepilogo.")
        assert win.start_run(use_com=False) is True
        _until(app, lambda: not win.is_busy, timeout=20.0)

        assert win.last_result is not None
        assert win.last_result.output_path is None
        card = win.chat_panel.result_cards()[-1]
        assert card.lbl_status.text() == "DA_VERIFICARE"
        assert "con successo" not in card.lbl_summary.text().lower()
        assert not card.btn_open_excel.isEnabled()
        assert not card.btn_save_wf.isEnabled()
    finally:
        win.close()


@pytest.mark.ui
def test_online_consent_dialog_and_masking(tmp_path: Path, monkeypatch) -> None:
    app = _qapp()
    src = _make_orders_book(tmp_path / "Budget_Segreto.xlsx")
    seen_payloads: list[str] = []

    def fake_chat(config, _messages):
        raise AssertionError("Should not reach LLM when consent is rejected")

    monkeypatch.setattr(assistant, "chat_completion", fake_chat)

    win = ExcelGuardModernWindow(
        default_output_dir=tmp_path / "out",
        workflows_dir=tmp_path / "wf",
    )
    try:
        win.set_provider(ProviderKind.CODEX)
        win.set_workbooks([src])

        def inspect_and_reject(summary: str, payload: str) -> bool:
            dlg = OnlineConsentDialog(summary, payload, palette=win._palette, parent=win)
            seen_payloads.append(dlg.payload_view.toPlainText())
            assert "Ordini" not in dlg.payload_view.toPlainText()
            assert "Budget_Segreto" not in dlg.payload_view.toPlainText()
            dlg.reject()
            return False

        win._consent_hook = inspect_and_reject
        win.chat_panel.composer.set_text("Crea un foglio riepilogo ordini.")
        assert win.start_run(use_com=False) is True
        _until(app, lambda: not win.is_busy, timeout=20.0)

        assert len(seen_payloads) == 1
        card = win.chat_panel.result_cards()[-1]
        assert card.lbl_status.text() == "ERRORE"
    finally:
        win.close()


@pytest.mark.ui
def test_followup_instruction_and_conversations_and_settings(tmp_path: Path, monkeypatch) -> None:
    app = _qapp()
    src = _make_orders_book(tmp_path / "ordini.xlsx")
    seen_prompts: list[str] = []

    def fake_chat(config, messages):
        if "actual_output_workbook" in messages[-1].content:
            return LLMResult("VERDICT: PASS\nOK.", ProviderKind.OLLAMA, config.model, 0.05, 10, 5)
        seen_prompts.append(messages[-1].content)
        return LLMResult(
            "Fatto.\n```python\n"
            "headers, rows = eg.read_table(INPUT_PATHS[0], sheet_name='Ordini')\n"
            "wb = openpyxl.Workbook()\n"
            "wb.remove(wb.active)\n"
            "eg.write_table(wb, 'Riepilogo', headers, rows)\n"
            "wb.save(OUTPUT_PATH)\n"
            "```",
            ProviderKind.OLLAMA,
            config.model,
            0.05,
            20,
            20,
        )

    monkeypatch.setattr(assistant, "chat_completion", fake_chat)

    win = ExcelGuardModernWindow(
        default_output_dir=tmp_path / "out",
        workflows_dir=tmp_path / "wf",
    )
    try:
        win.set_provider(ProviderKind.OLLAMA)
        win.set_workbooks([src])

        # Turn 1
        win.chat_panel.composer.set_text("Crea un foglio Riepilogo con tutti gli ordini.")
        win.start_run(use_com=False)
        _until(app, lambda: not win.is_busy, timeout=20.0)
        assert len(win.active_conversation.messages) == 2

        # Turn 2 (follow-up)
        win.chat_panel.composer.set_text("Ordina le righe per importo.")
        win.start_run(use_com=False)
        _until(app, lambda: not win.is_busy, timeout=20.0)
        assert len(win.active_conversation.messages) == 4
        assert len(seen_prompts) == 2
        assert "Nuova istruzione da applicare" in seen_prompts[1]

        # Use output as input
        first_out = win.last_result.output_path
        assert first_out is not None
        win.use_output_as_input(first_out)
        assert win.workbooks == [first_out]

        # New conversation & switch back
        prev_id = win.active_conversation.id
        win.new_conversation()
        assert len(win.conversations) == 2
        assert win.active_conversation.id != prev_id
        win.select_conversation(prev_id)
        assert win.active_conversation.id == prev_id

        # Settings dialog update
        dlg = AdvancedSettingsDialog(
            win.prefs,
            workflows_dir=win.workflows_dir,
            palette=win._palette,
            parent=win,
        )
        dlg._disc_radios[Disclosure.SYNTHETIC.value].setChecked(True)
        dlg.rb_light.setChecked(True)
        dlg._on_save()
        updated = dlg.updated_preferences()
        assert updated.disclosure == Disclosure.SYNTHETIC.value
        assert updated.theme == ThemeMode.LIGHT.value
    finally:
        win.close()


@pytest.mark.ui
def test_repair_audit_view_end_to_end(tmp_path: Path) -> None:
    app = _qapp()
    in_dir = tmp_path / "in"
    out_dir = tmp_path / "out"
    in_dir.mkdir()

    wb = Workbook()
    ws = wb.active
    ws.title = "Inv"
    ws.append(["Cod", "Qta"])
    ws.append(["  abc ", 10])
    wb.save(in_dir / "inv.xlsx")
    wb.close()

    rules_file = tmp_path / "rules.json"
    rules_file.write_text(
        '{"data_validations": [{"sheet": "Inv", "column": "A", '
        '"trim_whitespace": true, "normalize_case": "upper"}]}',
        encoding="utf-8",
    )

    win = ExcelGuardModernWindow(
        default_output_dir=out_dir,
        workflows_dir=tmp_path / "wf",
    )
    try:
        win.sidebar._switch_ws("repair")
        assert win.workspace_stack.currentIndex() == 1
        rv = win.repair_view
        rv.set_inputs([in_dir])
        rv.set_output_dir(out_dir)
        rv.set_rules_path(rules_file)

        assert rv.start_analyze() is True
        _until(app, lambda: not rv.is_busy, timeout=15.0)
        assert len(rv.last_analyses) == 1

        assert rv.start_repair(use_com=False) is True
        _until(app, lambda: not rv.is_busy, timeout=15.0)
        assert rv.last_summary is not None
        assert rv.tbl_summary.rowCount() == 1

        exported = rv.export_report(target_dir=out_dir, interactive=False)
        assert exported is not None
        assert exported[0].exists() and exported[1].exists()
    finally:
        win.close()


@pytest.mark.ui
def test_formula_without_com_and_responsive_dpi(tmp_path: Path, monkeypatch) -> None:
    configure_high_dpi()
    app = _qapp()
    src = _make_orders_book(tmp_path / "ordini.xlsx")

    def fake_chat(config, messages):
        if "actual_output_workbook" in messages[-1].content:
            return LLMResult("VERDICT: PASS\nOK.", ProviderKind.OLLAMA, config.model, 0.05, 10, 5)
        return LLMResult(
            "Fatto.\n```python\n"
            "wb = openpyxl.Workbook()\n"
            "ws = wb.active\n"
            "ws.title = 'Riepilogo'\n"
            "ws.append(['Voce', 'Valore'])\n"
            "ws.append(['A', 10])\n"
            "ws.append(['Totale', '=SUM(B2:B2)'])\n"
            "wb.save(OUTPUT_PATH)\n"
            "```",
            ProviderKind.OLLAMA,
            config.model,
            0.05,
            20,
            20,
        )

    monkeypatch.setattr(assistant, "chat_completion", fake_chat)

    win = ExcelGuardModernWindow(
        default_output_dir=tmp_path / "out",
        workflows_dir=tmp_path / "wf",
    )
    try:
        # Responsive sidebar auto-collapse below 1060px
        win.resize(1400, 860)
        win.show()
        app.processEvents()
        assert win.sidebar.isVisible() is True

        win.resize(1000, 680)
        app.processEvents()
        assert win.sidebar.isVisible() is False

        win.resize(1400, 860)
        app.processEvents()
        assert win.sidebar.isVisible() is True

        # Formula output without Excel COM must never report VALIDATO
        win.set_provider(ProviderKind.OLLAMA)
        win.set_workbooks([src])
        win.chat_panel.composer.set_text("Crea un foglio Riepilogo con somma.")
        assert win.start_run(use_com=False) is True
        _until(app, lambda: not win.is_busy, timeout=20.0)

        assert win.last_result is not None
        assert win.last_result.status == WorkbookStatus.DA_VERIFICARE
        card = win.chat_panel.result_cards()[-1]
        assert card.lbl_status.text() == "DA_VERIFICARE"
        assert not card.btn_save_wf.isEnabled()
    finally:
        win.close()


@pytest.mark.ui
def test_modern_ui_live_codex(tmp_path: Path, monkeypatch) -> None:
    if os.getenv("EXCELGUARD_TEST_V07_CODEX") != "1":
        pytest.skip("Enable EXCELGUARD_TEST_V07_CODEX=1 for live Codex Modern UI E2E.")
    from scripts.benchmark_v06 import INSTRUCTIONS, prepare_inputs, verify_oracle

    configure_high_dpi()
    app = _qapp()
    sources = prepare_inputs("multisheet_lookup", tmp_path / "in")
    orig_bytes = [p.read_bytes() for p in sources]
    seen_payloads: list[str] = []

    win = ExcelGuardModernWindow(
        default_output_dir=tmp_path / "out",
        workflows_dir=tmp_path / "wf",
    )
    win.resize(1400, 860)
    win.show()
    try:
        win.set_provider(ProviderKind.CODEX)
        assert "Shield" in win.header.btn_privacy.text()

        win.probe_active_provider()
        _until(
            app,
            lambda: "Codex" in win.header.btn_auth.toolTip()
            and "ChatGPT" in win.header.btn_auth.toolTip(),
            timeout=25.0,
        )

        win.set_workbooks(sources)

        def inspect_and_approve(summary: str, payload: str) -> bool:
            dlg = OnlineConsentDialog(summary, payload, palette=win._palette, parent=win)
            text = dlg.payload_view.toPlainText()
            for raw_marker in ("Ordini", "Listino", "Widget-A", "Prezzo_Unitario", "ORD-01"):
                assert not re.search(rf"(?<!\w){re.escape(raw_marker)}(?!\w)", text), (
                    f"Unmasked marker leaked: {raw_marker}"
                )
            seen_payloads.append(text)
            dlg.accept()
            return True

        win._consent_hook = inspect_and_approve

        # Turn 1: Live Codex inference + COM recalc + strict oracle
        win.chat_panel.composer.set_text(INSTRUCTIONS["multisheet_lookup"])
        assert win.start_run(use_com=True) is True
        _until(app, lambda: not win.is_busy, timeout=180.0)

        assert len(seen_payloads) == 1
        assert win.last_result is not None
        assert win.last_result.status == WorkbookStatus.VALIDATO, win.last_result.error_detail
        assert win.last_result.provider == "codex"
        assert win.last_result.used_com is True
        oracle = verify_oracle(
            "multisheet_lookup", win.last_result.output_path, sources, orig_bytes
        )
        assert not oracle, oracle

        card1 = win.chat_panel.result_cards()[-1]
        assert card1.lbl_status.text() == "VALIDATO"
        assert "Dettaglio_Ordini" in win.preview.current_sheet_names()
        assert "Riepilogo_Area" in win.preview.current_sheet_names()
        diag_json = json.loads(card1.diagnostics.copy_sanitized_diagnostics())
        assert diag_json["status"] == "VALIDATO"

        # Turn 2: Exact cache replay with 0 LLM calls and no consent prompt
        win.chat_panel.composer.set_text(INSTRUCTIONS["multisheet_lookup"])
        assert win.start_run(use_com=True) is True
        _until(app, lambda: not win.is_busy, timeout=45.0)
        assert win.last_result.status == WorkbookStatus.VALIDATO
        assert win.last_result.from_cache is True
        assert win.last_result.total_prompt_tokens == 0
        assert len(seen_payloads) == 1

        # Turn 3: Follow-up instruction with conversational context
        followup = (
            "Nel foglio Riepilogo_Area aggiungi una colonna Quota_Pct con formula Excel "
            "che calcola la quota del Netto di ciascuna area sul totale generale e "
            "formatta i fogli."
        )
        win.chat_panel.composer.set_text(followup)
        assert win.start_run(use_com=True) is True
        _until(app, lambda: not win.is_busy, timeout=180.0)

        assert len(seen_payloads) == 2
        assert "Nuova istruzione da applicare" in seen_payloads[1]
        assert win.last_result.status == WorkbookStatus.VALIDATO, win.last_result.error_detail
        assert win.last_result.used_com is True
        wb_fu = load_workbook(win.last_result.output_path, data_only=True)
        try:
            ws_area = wb_fu["Riepilogo_Area"]
            headers_area = [c.value for c in ws_area[1]]
            assert "Quota_Pct" in headers_area
            q_col = headers_area.index("Quota_Pct") + 1
            pct_vals = [
                ws_area.cell(r, q_col).value
                for r in range(2, ws_area.max_row)
                if isinstance(ws_area.cell(r, q_col).value, (int, float))
            ]
            assert len(pct_vals) >= 2
            assert abs(sum(pct_vals) - 1.0) < 1e-4
        finally:
            wb_fu.close()
    finally:
        win.close()
