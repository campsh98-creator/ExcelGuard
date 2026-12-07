"""Exercise the online boundary, verified cache, and real Windows Copilot flow."""

from __future__ import annotations

import json
import os
import time
import tkinter as tk

import openpyxl
import pytest

from excelguard.copilot import groq_llm
from excelguard.copilot.gui_tab import _GROQ, _PYTHON
from excelguard.copilot.privacy import Disclosure, PrivacyError, build_private_context
from excelguard.copilot.profiler import profile_workbook
from excelguard.gui import ExcelGuardApp
from excelguard.models import WorkbookStatus
from scripts.copilot_benchmark_data import TASKS, build_workbook, compare


@pytest.fixture
def synthetic_book(tmp_path):
    source = tmp_path / "private-fixture.xlsx"
    build_workbook(source, include_heldout=True)
    return source


def test_schema_and_samples_hide_originals_and_restore_workbook_literals(synthetic_book):
    workbook = openpyxl.load_workbook(synthetic_book)
    workbook["Scheduling Ledger"]["E3"] = "=1+82736281"
    workbook.save(synthetic_book)
    workbook.close()
    profile = profile_workbook(synthetic_book)
    for mode in Disclosure:
        shield = build_private_context(
            TASKS["heldout_calendar"], profile, mode, authorize_sample=True
        )
        sent = json.dumps(shield.outbound)
        for marker in (
            str(synthetic_book), "private-fixture", "Scheduling Ledger", "Ticket Code", "Due Date",
            "Amber", "Cobalt", "Desk", "Waiting Review", "CONFIDENTIAL-TREE-816", "82736281",
            "A001", "19/01/2029",
        ):
            assert marker not in sent
        assert "2029" in sent
        assert ("samples" in shield.outbound) == (mode != Disclosure.SCHEMA)
        aliases = {original: key for key, original in shield.local_values.items()}
        assert shield.restore([aliases["Waiting Review"], aliases["Segment"]]) == [
            "Waiting Review", "Segment",
        ]
        with pytest.raises(PrivacyError, match="senza corrispondenza"):
            shield.restore("EG_V99999")
    with pytest.raises(PrivacyError, match="Autorizza esplicitamente"):
        build_private_context(
            TASKS["heldout_calendar"], profile, Disclosure.SAMPLE, authorize_sample=False
        )


@pytest.mark.parametrize(
    "secret", [r"C:\Private\Book.xlsx", "alice@example.org", "1234567890", "account ID 4831"],
)
def test_confidential_fragment_blocks_before_payload_preview(synthetic_book, secret):
    def reject_call(_payload):
        pytest.fail("A blocked request reached the outbound preview")

    plan = groq_llm.plan_with_groq(
        f"Filter rows and mention {secret}.", [profile_workbook(synthetic_book)],
        mode_override="new_workbook", disclosure=Disclosure.SCHEMA, approve_payload=reject_call,
    )
    assert plan.has_blocking_ambiguities and not plan.operations
    assert "Istruzioni bloccate" in plan.ambiguities[0].message
    assert secret not in plan.ambiguities[0].message


def test_groq_sdk_sends_the_exact_preview_and_cancel_prevents_send(synthetic_book, monkeypatch):
    pytest.importorskip("groq")
    httpx = pytest.importorskip("httpx")
    sdk_client = httpx.Client
    requests = []
    previews = []

    def handle(request):
        requests.append(json.loads(request.content))
        assert request.url.host == "api.groq.com"
        return httpx.Response(200, json={
            "choices": [{"finish_reason": "stop", "message": {
                "content": json.dumps({"source": "", "issues": ["clarify"],
                                       "filters": [], "calculated": []}),
            }}],
        })

    class MockClient(sdk_client):
        def __init__(self, **kwargs):
            super().__init__(**kwargs, transport=httpx.MockTransport(handle))

    monkeypatch.setattr(httpx, "Client", MockClient)
    monkeypatch.setattr(groq_llm, "configured_api_key", lambda: "test-value")
    profile = profile_workbook(synthetic_book)
    kwargs = {"mode_override": "new_workbook", "disclosure": Disclosure.SCHEMA}

    def approve(payload):
        previews.append(json.loads(payload))
        return True

    rejected = groq_llm.plan_with_groq(
        TASKS["heldout_calendar"], [profile], approve_payload=lambda _body: False, **kwargs
    )
    assert not requests
    assert "annullato" in rejected.ambiguities[0].message
    plan = groq_llm.plan_with_groq(
        TASKS["heldout_calendar"], [profile], approve_payload=approve, **kwargs
    )
    assert requests == previews
    assert plan.has_blocking_ambiguities
    payload = json.dumps(requests)
    assert "test-value" not in payload and "CONFIDENTIAL-TREE-816" not in payload


def test_missing_category_filter_and_swapped_sheet_name_are_blocking(synthetic_book, monkeypatch):
    profile = profile_workbook(synthetic_book)
    instruction = TASKS["inventory"]
    private = build_private_context(instruction, profile, Disclosure.SCHEMA, authorize_sample=False)
    names = {original: key for key, original in private.local_values.items()}
    calls = []

    def incomplete(body, _schema, *, review):
        assert not review
        calls.append(json.loads(body["messages"][1]["content"]))
        return ({
            "source": names["Stock Ledger"], "issues": [],
            "filters": [
                {"column": names["Units"], "kind": "numeric_compare", "operator": "<", "value": 8},
            ],
            "calculated": [], "detail": {"name": "Output", "columns": []},
        }, "test-response")

    monkeypatch.setattr(groq_llm, "_send", incomplete)
    plan = groq_llm.plan_with_groq(
        instruction, [profile], mode_override="new_workbook", disclosure=Disclosure.SCHEMA,
        approve_payload=lambda _body: True,
    )
    assert len(calls) == 2
    assert names["Active"] in calls[1]["repair"] and "Active" not in calls[1]["repair"]
    assert plan.has_blocking_ambiguities and not plan.review_digest
    assert any("Reorder" in ambiguity.message for ambiguity in plan.ambiguities)


def _widget_named(root, name):
    if root.winfo_name() == name:
        return root
    return next((found for child in root.winfo_children()
                 if (found := _widget_named(child, name)) is not None), None)


def _until(root, done, timeout=180):
    deadline = time.monotonic() + timeout
    while not done() and time.monotonic() < deadline:
        root.update()
        time.sleep(0.02)
    root.update()
    assert done()


@pytest.mark.gui
def test_windows_desktop_groq_heldout_calendar(synthetic_book, tmp_path):
    if os.getenv("EXCELGUARD_TEST_V05_GROQ") != "1":
        pytest.skip("Enable with an approved Groq Free key and the synthetic fixture.")
    task = "heldout_calendar"
    original = synthetic_book.read_bytes()
    attachment = tmp_path / "private-instructions.txt"
    attachment.write_text(TASKS[task], encoding="utf-8")
    root = tk.Tk()
    previews = []
    try:
        ui = ExcelGuardApp(root).copilot
        ui.parent.master.select(ui.parent)
        ui.workflows_dir = tmp_path / "workflows"
        ui._cache_dir = ui.workflows_dir / ".verified"
        ui.set_workbooks([synthetic_book])
        ui.set_output_dir(tmp_path / "verified")
        ui.provider_var.set(_GROQ)
        assert ui.attach_instruction_document(attachment)
        root.update()

        def verify_preview():
            dialog = _widget_named(root, "groq_preview")
            if dialog is not None:
                content = _widget_named(dialog, "payload").get("1.0", "end-1c")
                previews.append(content)
                if any(marker in content for marker in (
                    "private-fixture", "private-instructions", "CONFIDENTIAL-TREE-816",
                    "Scheduling Ledger", "Waiting Review", "Amber", "Cobalt", "Desk",
                )):
                    dialog.destroy()
                    return
                _widget_named(dialog, "approve").invoke()
            if ui.is_busy:
                root.after(20, verify_preview)

        ui.btn_preview.invoke()
        root.after(20, verify_preview)
        _until(root, lambda: not ui.is_busy)
        assert len(previews) >= 2, ui.diagnostics()
        assert not ui.current_plan.has_blocking_ambiguities, ui.diagnostics()
        assert ui.current_plan.source_tables[0][:2] == ("Scheduling Ledger", 1)
        ui.btn_execute.invoke()
        _until(root, lambda: not ui.is_busy)
        assert ui.last_result.validation.status is WorkbookStatus.VALIDATO, ui.diagnostics()
        assert not compare(task, ui.last_result.output_path, synthetic_book, original)
        ui.copy_diagnostics()
        assert "Groq" in root.clipboard_get()
        evidence = tmp_path / "desktop-diagnostics.log"
        evidence.write_text(root.clipboard_get(), encoding="utf-8")

        ui.provider_var.set(_PYTHON)
        ui.btn_preview.invoke()
        assert "riutilizzato in locale" in ui.diagnostics()
        assert ui.current_plan.review_digest
    finally:
        root.destroy()
