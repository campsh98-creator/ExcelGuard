"""Synthetic regression for the Groq planning failures observed in v0.5."""

from __future__ import annotations

import json
import os
import tkinter as tk
from datetime import datetime
from tkinter import messagebox

import pytest
from openpyxl import Workbook, load_workbook
from test_copilot_v05 import _until, _widget_named

from excelguard.copilot import groq_llm
from excelguard.copilot.gui_tab import _GROQ, _PYTHON
from excelguard.copilot.models import OperationType as Op
from excelguard.copilot.privacy import Disclosure, build_private_context
from excelguard.copilot.profiler import profile_workbook
from excelguard.gui import ExcelGuardApp
from excelguard.models import WorkbookStatus

INSTRUCTIONS = {
    "it": (
        "Usa il foglio Registro operativo. Nella colonna Stato intervento tieni solo "
        '"Aperto" o "Sospeso". Per Data prevista tieni le date del 2027 e le righe '
        'con "Da assegnare". Escludi le date vuote, le date non valide e gli altri anni. '
        'Crea un foglio di dettaglio chiamato "Dettaglio" con tutte le colonne in ordine '
        'originale. Crea un foglio di riepilogo chiamato "Mensile" con colonne Mese e '
        "Conteggio. Raggruppa per mese di Data prevista e includi tutti i dodici mesi "
        'anche senza righe. Mostra "Da assegnare" in un gruppo dopo dicembre. '
        "Moltiplica solo il totale generale per 2,5 con una formula Excel. "
        'Usa "Totale generale" come etichetta e formatta entrambi i fogli.'
    ),
    "en": (
        'Use the Registro operativo sheet. In Stato intervento, keep only "Aperto" or '
        '"Sospeso". For Data prevista keep dates in calendar year 2027 or rows marked '
        '"Da assegnare". Exclude blank dates, invalid dates and all other years. '
        'Create a detail sheet named "Dettaglio" with all columns in source order. '
        'Create a summary sheet named "Mensile" with columns Mese and Conteggio. Group by '
        "month of Data prevista and include all twelve months, even those with no rows. "
        'Show "Da assegnare" in a group after December. Multiply only the grand total by '
        '2.5 using an Excel formula. Label it "Totale generale" and format both sheets.'
    ),
}
HEADERS = (
    "Codice",
    "Stato intervento",
    "Data prevista",
    "Stato amministrativo",
    "Data registrata",
    "Nota interna",
)
ROWS = [
    ("A01", "Aperto", datetime(2027, 1, 4), "Sospeso", datetime(2028, 3, 5), "FICTITIOUS-LILAC"),
    ("A02", "Sospeso", "18/01/2027", "Chiuso", datetime(2027, 1, 18), "seconda riga"),
    ("A03", "Aperto", datetime(2027, 4, 3), "Chiuso", datetime(2027, 3, 1), None),
    ("A04", "Sospeso", "Da assegnare", "Aperto", datetime(2027, 5, 1), None),
    ("A05", "Aperto", None, "Aperto", datetime(2027, 1, 1), "vuota"),
    ("A06", "Chiuso", datetime(2027, 4, 5), "Aperto", datetime(2027, 4, 5), "altro stato"),
    ("A07", "Aperto", datetime(2028, 12, 4), "Sospeso", datetime(2027, 1, 1), "altro anno"),
    ("A08", "Sospeso", "testo non valido", "Sospeso", datetime(2027, 11, 1), "invalida"),
    ("A09", "Sospeso", datetime(2027, 12, 4), "Chiuso", "Da assegnare", None),
    ("A10", "Aperto", datetime(2026, 12, 4), "Aperto", datetime(2027, 12, 1), "vecchia"),
]


def build_workbook(path):
    book = Workbook()
    book.remove(book.active)
    for name, rows in [
        ("Previsioni", [ROWS[5]] * 20),
        ("Registro operativo", ROWS),
        ("Archivio operativo", ROWS[-3:]),
    ]:
        sheet = book.create_sheet(name)
        sheet.append(HEADERS)
        for row in rows:
            sheet.append(row)
    book.save(path)
    book.close()


@pytest.fixture
def source(tmp_path):
    workbook = tmp_path / "private-fixture.xlsx"
    build_workbook(workbook)
    return workbook


def _broken_report(names):
    return {
        "source": names["Registro operativo"],
        "issues": [],
        "calculated": [],
        "filters": [
            {
                "column": names["Stato amministrativo"],
                "kind": "category_include",
                "values": [names["Aperto"], names["Sospeso"]],
            },
            {
                "column": names["Data registrata"],
                "kind": "date_filter",
                "include_undefined": True,
                "undefined_values": ["2027", "January", names["Da assegnare"]],
            },
        ],
        "detail": {"name": names["Dettaglio"], "columns": [], "formatted": True},
        "group": {
            "name": names["Mensile"],
            "column": names["Data registrata"],
            "period": "month",
            "label": "Mese",
            "count_label": "Conteggio",
            "fill_years": [],
            "measures": [],
            "formulas": True,
            "grand_total": {
                "label": "Totale generale",
                "scale": {"column": "Conteggio", "factor": 2.5},
            },
        },
    }


@pytest.mark.parametrize("language", INSTRUCTIONS)
def test_exact_filters_and_calendar_are_repaired_before_review(source, monkeypatch, language):
    profile = profile_workbook(source)
    request = INSTRUCTIONS[language]
    context = build_private_context(request, profile, Disclosure.SCHEMA, authorize_sample=False)
    names = {value: alias for alias, value in context.local_values.items()}
    broken = _broken_report(names)
    wire = []

    def fake_send(body, _schema, *, review):
        payload = json.loads(body["messages"][1]["content"])
        wire.append(payload)
        if review:
            fixed = payload["report"]
            assert fixed["group"]["fill_years"] == [2027]
            assert fixed["group"]["column"] == names["Data prevista"]
            assert len(fixed["filters"]) == 2
            assert any(r.get("include_years") == [2027] for r in fixed["filters"])
            return {"issues": []}, "reviewed"
        return broken, "synthetic incomplete proposal"

    monkeypatch.setattr(groq_llm, "_send", fake_send)
    plan = groq_llm.plan_with_groq(
        request,
        [profile],
        mode_override="new_workbook",
        disclosure=Disclosure.SCHEMA,
        approve_payload=lambda _body: True,
    )
    assert not plan.has_blocking_ambiguities, plan.ambiguities
    assert len(wire) == 2 and "explicit_constraints" in wire[0]
    assert len(plan.operations) == 4
    filters = next(op.params["rules"] for op in plan.operations if op.op == Op.FILTER_ROWS)
    assert {rule["column"] for rule in filters} == {"Stato intervento", "Data prevista"}
    date_filter = next(rule for rule in filters if rule["kind"] == "date_filter")
    assert date_filter["undefined_values"] == ["Da assegnare"]
    assert date_filter["include_blanks"] is False
    assert "FICTITIOUS-LILAC" not in json.dumps(wire)


def test_http_400_captured_and_fallback_approved_once(source, tmp_path, monkeypatch):
    pytest.importorskip("groq")
    httpx = pytest.importorskip("httpx")
    original = httpx.Client
    sent = []
    approved = []
    request = INSTRUCTIONS["en"]
    profile = profile_workbook(source)
    private = build_private_context(request, profile, Disclosure.SCHEMA, authorize_sample=False)
    aliases = {value: alias for alias, value in private.local_values.items()}

    def reply(req):
        body = json.loads(req.content)
        sent.append(body)
        if len(sent) == 1:
            return httpx.Response(
                400,
                json={
                    "error": {
                        "type": "invalid_request_error",
                        "code": "invalid_json_schema",
                        "message": (
                            "invalid JSON schema for response_format: /required "
                            "in org_private0001; "
                            "token testkey-hidden or user@example.org"
                        ),
                        "failed_generation": "FICTITIOUS-LILAC",
                    }
                },
            )
        report = _broken_report(aliases) if len(sent) == 2 else {"issues": []}
        return httpx.Response(
            200,
            json={
                "choices": [
                    {
                        "finish_reason": "stop",
                        "message": {
                            "content": json.dumps(report),
                        },
                    }
                ]
            },
        )

    class Client(original):
        def __init__(self, **kwargs):
            super().__init__(**kwargs, transport=httpx.MockTransport(reply))

    def approve(payload):
        approved.append(json.loads(payload))
        return True

    monkeypatch.setattr(httpx, "Client", Client)
    monkeypatch.setattr(groq_llm, "configured_api_key", lambda: "testkey-hidden")
    plan = groq_llm.plan_with_groq(
        request,
        [profile],
        mode_override="new_workbook",
        disclosure=Disclosure.SCHEMA,
        approve_payload=approve,
        diagnostics_dir=tmp_path / "diagnostics",
    )
    assert not plan.has_blocking_ambiguities, plan.ambiguities
    assert sent == approved
    assert [body["response_format"]["type"] for body in sent] == [
        "json_schema",
        "json_object",
        "json_schema",
    ]
    saved = next((tmp_path / "diagnostics").glob("groq-*.json")).read_text(encoding="utf-8")
    assert json.loads(saved)["requests"][0]["error"] == {
        "status": 400,
        "type": "invalid_request_error",
        "code": "invalid_json_schema",
        "message": "invalid JSON schema for response_format: /required in [redatto]; "
        "token [redatto] or [redatto]",
    }
    assert not any(
        term in saved
        for term in (
            "private0001",
            "testkey-hidden",
            "example.org",
            "FICTITIOUS-LILAC",
            "private-fixture",
        )
    )


def test_ungrounded_review_cannot_accept_or_invent_requirements(source, monkeypatch):
    profile = profile_workbook(source)
    request = INSTRUCTIONS["en"]
    private = build_private_context(request, profile, Disclosure.SCHEMA, authorize_sample=False)
    aliases = {value: alias for alias, value in private.local_values.items()}

    def fake_send(_body, _schema, *, review):
        if review:
            return {
                "issues": [
                    {"excerpt": "Add a chart for all employees.", "reason": "A chart is required."}
                ]
            }, "unsupported finding"
        return _broken_report(aliases), "synthetic proposal"

    monkeypatch.setattr(groq_llm, "_send", fake_send)
    plan = groq_llm.plan_with_groq(
        request,
        [profile],
        mode_override="new_workbook",
        disclosure=Disclosure.SCHEMA,
        approve_payload=lambda _body: True,
    )
    assert plan.has_blocking_ambiguities and not plan.review_digest
    assert len(plan.operations) == 4
    assert "non cita un requisito" in plan.ambiguities[0].message
    assert "chart" not in plan.ambiguities[0].message


def _check_calendar(output):
    expected_detail = [HEADERS, *(ROWS[i] for i in [0, 1, 2, 3, 8])]
    monthly = [(f"2027-{month:02}", {1: 2, 4: 1, 12: 1}.get(month, 0)) for month in range(1, 13)]
    with output.open("rb") as stream:
        book = load_workbook(stream, data_only=True)
        try:
            assert book.sheetnames == ["Dettaglio", "Mensile"]
            assert list(book["Dettaglio"].values) == expected_detail
            summary = book["Mensile"]
            assert list(summary.values) == [
                ("Mese", "Conteggio"),
                *monthly,
                ("Da assegnare", 1),
                ("Totale generale", 12.5),
            ]
            assert summary.freeze_panes == "A2" and summary["B15"].font.bold
        finally:
            book.close()
    with output.open("rb") as stream:
        book = load_workbook(stream, data_only=False)
        try:
            formulas = [
                (sheet.title, cell.coordinate, cell.value)
                for sheet in book
                for row in sheet
                for cell in row
                if cell.data_type == "f"
            ]
            assert formulas == [("Mensile", "B15", "=SUM(B2:B14)*(2.5)")]
        finally:
            book.close()


@pytest.mark.gui
@pytest.mark.parametrize("language", INSTRUCTIONS)
def test_live_groq_desktop(source, tmp_path, monkeypatch, language):
    if os.getenv("EXCELGUARD_TEST_V051_GROQ") != "1":
        pytest.skip("Enable with an approved Groq Free key and the synthetic fixture.")
    # The Italian case exercises a real HTTP 400 and the actual fallback against Groq.
    if language == "it":
        make_body = groq_llm._request_body
        inject = True

        def first_invalid_schema(*args, **kwargs):
            nonlocal inject
            body = make_body(*args, **kwargs)
            if inject:
                del body["response_format"]["json_schema"]["schema"]["required"]
                inject = False
            return body

        monkeypatch.setattr(groq_llm, "_request_body", first_invalid_schema)

    original = source.read_bytes()
    root = tk.Tk()
    previews = []
    alerts = []

    def record_alert(_title, message, **_kwargs):
        alerts.append(message)

    monkeypatch.setattr(messagebox, "showerror", record_alert)
    monkeypatch.setattr(messagebox, "showwarning", record_alert)
    try:
        ui = ExcelGuardApp(root).copilot
        ui.parent.master.select(ui.parent)
        ui.workflows_dir = tmp_path / "workflows"
        ui._cache_dir = ui.workflows_dir / ".verified"
        ui.set_workbooks([source])
        ui.set_output_dir(tmp_path / "verified")
        ui.provider_var.set(_GROQ)
        ui.set_instruction_text(INSTRUCTIONS[language])
        root.update()

        def accept_preview():
            dialog = _widget_named(root, "groq_preview")
            if dialog is None:
                alerts.append("The expected Groq preview did not open.")
                return
            text = _widget_named(dialog, "payload").get("1.0", "end-1c")
            markers = ("Registro operativo", "Stato intervento", "Data registrata", "Aperto",
                       "Da assegnare", "FICTITIOUS-LILAC", "private-fixture")
            if any(value in text for value in markers):
                alerts.append("The Groq preview contains an unmasked synthetic marker.")
                dialog.destroy()
                return
            previews.append(json.loads(text))
            _widget_named(dialog, "approve").invoke()

        show_preview = ui._show_payload_preview

        def watch_preview(payload, mode):
            root.after(25, accept_preview)
            return show_preview(payload, mode)

        monkeypatch.setattr(ui, "_show_payload_preview", watch_preview)

        def plan_finished():
            ui.pump_events()
            return not ui.is_busy

        ui.btn_preview.invoke()
        _until(root, plan_finished)
        assert not alerts, alerts
        assert not ui.current_plan.has_blocking_ambiguities, ui.diagnostics()
        assert ui.current_plan.source_tables[0][:2] == ("Registro operativo", 1)
        kinds = [body["response_format"]["type"] for body in previews]
        if language == "it":
            assert kinds.count("json_object") == 1
        else:
            assert 2 <= len(kinds) <= 4 and set(kinds) == {"json_schema"}
        ui.btn_execute.invoke()
        _until(root, lambda: not ui.is_busy)
        assert ui.last_result.validation.status is WorkbookStatus.VALIDATO, ui.diagnostics()
        _check_calendar(ui.last_result.output_path)
        assert source.read_bytes() == original
        ui.copy_diagnostics()
        clipboard = root.clipboard_get()
        assert "Diagnostica Groq sanificata" in clipboard
        log = next((ui.workflows_dir / ".diagnostics").glob("groq-*.json"))
        events = json.loads(log.read_text(encoding="utf-8"))["requests"]
        ui.copy_groq_diagnostics()
        assert json.loads(root.clipboard_get())["requests"] == events
        if language == "it":
            assert "Groq HTTP 400" in clipboard
            assert events[0]["error"]["type"] == "invalid_request_error"
            assert "/required" in events[0]["error"]["message"]
        (tmp_path / "desktop-diagnostics.log").write_text(clipboard, encoding="utf-8")
        ui.provider_var.set(_PYTHON)
        ui.btn_preview.invoke()
        assert "riutilizzato in locale" in ui.diagnostics()
    finally:
        root.destroy()
