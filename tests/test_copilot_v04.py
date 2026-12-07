"""Verify structured reports against answers independent of the planner and workbook writer."""

from __future__ import annotations

import json
import os
import time
import tkinter as tk
from dataclasses import replace

import pytest

from excelguard.copilot import structured
from excelguard.copilot.engine import execute_copilot_plan
from excelguard.copilot.profiler import profile_workbook
from excelguard.gui import ExcelGuardApp
from excelguard.models import WorkbookStatus
from scripts.copilot_benchmark_data import TASKS, build_workbook, compare


@pytest.mark.parametrize(
    ("task", "intent"),
    [
        (
            "inventory",
            {
                "source": "Stock Ledger",
                "issues": [],
                "filters": [
                    {"column": "State", "kind": "category_include", "values": ["Active"]},
                    {"column": "Units", "kind": "numeric_compare", "operator": "<", "value": 8},
                ],
                "calculated": [{"name": "Value", "expression": "[Units] * [Unit Price]"}],
                "detail": {
                    "name": "Reorder",
                    "columns": ["SKU", "Units", "Unit Price", "Value"],
                    "sort": [{"column": "Units", "descending": False}],
                },
            },
        ),
        (
            "quality",
            {
                "source": "Quality Log",
                "issues": [],
                "detail": {
                    "name": "Quality",
                    "columns": ["Team", "Samples", "Mean Score"],
                    "sort": [{"column": "Team", "descending": False}],
                },
                "group": {
                    "name": "Quality",
                    "column": "Team",
                    "period": "column",
                    "label": "Team",
                    "count_label": "Samples",
                    "measures": [
                        {"column": "Score", "alias": "Mean Score", "func": "avg"},
                        {"column": "Score", "alias": "Samples", "func": "count_nonblank"},
                    ],
                    "grand_total": {"label": "Overall"},
                },
            },
        ),
    ],
)
def test_report_compiler_handles_named_columns_and_summary_projection(
    tmp_path, monkeypatch, task, intent
):
    source = tmp_path / "synthetic.xlsx"
    build_workbook(source)
    original = source.read_bytes()
    replies = iter([(intent, "plan"), ({"issues": []}, "review")])

    def ask(_model, _guide, context, _schema, *, review):
        if review and task == "quality":
            group = context["report"]["group"]
            assert "period" not in group and "grand_total" not in group
            assert group["count_label"] == "Samples"
            assert group["measures"] == [{"column": "Score", "alias": "Mean Score", "func": "avg"}]
        return next(replies)

    monkeypatch.setattr(structured, "_ask", ask)
    plan = structured.plan_structured(
        TASKS[task],
        [profile_workbook(source)],
        model="gpt-oss:20b",
        mode_override="new_workbook",
    )
    run = execute_copilot_plan(plan, tmp_path / "out", use_com=False)
    assert run.validation.status is WorkbookStatus.VALIDATO, run.validation
    assert run.output_path is not None
    assert not compare(task, run.output_path, source, original)


def test_reviewed_report_is_verified_without_excel_and_blocks_changed_plan(tmp_path, monkeypatch):
    source = tmp_path / "synthetic.xlsx"
    build_workbook(source)
    original = source.read_bytes()
    intent = {
        "source": "Event Register",
        "issues": [],
        "filters": [
            {"column": "Class", "kind": "category_include", "values": ["Launch", "Retrofit"]},
            {
                "column": "Planned Date",
                "kind": "date_filter",
                "include_years": [2027],
                "include_undefined": True,
                "include_blanks": True,
                "undefined_values": ["Unscheduled"],
            },
        ],
        "detail": {"name": "Records"},
        "group": {
            "name": "Monthly",
            "column": "Planned Date",
            "period": "month",
            "label": "Month",
            "count_label": "Count",
            "fill_years": [2027],
            "undefined_label": "Unscheduled",
            "grand_total": {"label": "Grand Total", "scale": {"column": "Count", "factor": 2.5}},
        },
    }
    replies = iter([(intent, "plan"), ({"issues": []}, "review")])
    monkeypatch.setattr(structured, "_ask", lambda *args, **kwargs: next(replies))
    plan = structured.plan_structured(
        TASKS["calendar"],
        [profile_workbook(source)],
        model="gpt-oss:20b",
        mode_override="new_workbook",
    )
    run = execute_copilot_plan(plan, tmp_path / "out", use_com=False)
    assert run.validation.status is WorkbookStatus.VALIDATO, run.validation
    assert run.output_path is not None
    assert not compare("calendar", run.output_path, source, original)
    changed = replace(plan, raw_instruction=plan.raw_instruction + "\nDivide the totals by four.")
    rejected = execute_copilot_plan(changed, tmp_path / "bad", use_com=False)
    assert rejected.output_path is None
    assert rejected.validation.status is WorkbookStatus.REVISIONE_MANUALE


@pytest.mark.gui
@pytest.mark.parametrize(
    ("task", "sheet", "header_row"),
    [("calendar", "Event Register", 3), ("quality", "Quality Log", 1)],
)
def test_structured_desktop_with_live_ollama_and_document(
    tmp_path, monkeypatch, task, sheet, header_row
):
    if os.getenv("EXCELGUARD_TEST_V04_OLLAMA") != "1":
        pytest.skip("Set EXCELGUARD_TEST_V04_OLLAMA=1 to run live local inference")
    source = tmp_path / "synthetic.xlsx"
    build_workbook(source)
    original = source.read_bytes()
    instructions = tmp_path / "instructions.txt"
    instructions.write_text(TASKS[task], encoding="utf-8")
    diagnostics = tmp_path / "diagnostics.log"
    model = os.getenv("EXCELGUARD_V04_TEST_MODEL", "gpt-oss:20b")
    ask = structured._ask

    def trace(*args, **kwargs):
        response, note = ask(*args, **kwargs)
        with (tmp_path / "synthetic-ollama.jsonl").open("a", encoding="utf-8") as file:
            file.write(json.dumps({"response": response, "activity": note}) + "\n")
        return response, note

    monkeypatch.setattr(structured, "_ask", trace)
    root = tk.Tk()
    try:
        app = ExcelGuardApp(root)
        ui = app.copilot
        ui.parent.master.select(ui.parent)
        ui.set_workbooks([source])
        ui.set_output_dir(tmp_path / "output")
        ui.use_local_llm_var.set(True)
        ui.model_var.set(model)
        assert ui.attach_instruction_document(instructions)
        root.update()
        assert ui.start_execute(use_com=False) is False
        ui.btn_preview.invoke()
        deadline = time.monotonic() + 1250
        while ui.is_busy and time.monotonic() < deadline:
            root.update()
            time.sleep(0.03)
        root.update()
        assert not ui.is_busy, ui.diagnostics()
        plan = ui.current_plan
        assert plan is not None and not plan.has_blocking_ambiguities, ui.diagnostics()
        assert plan.source_tables[0][:2] == (sheet, header_row)
        assert plan.interpretation_source == f"structured_ollama:{model}"
        assert "(revisione)" in ui.diagnostics()
        assert ui.last_result is None
        ui.btn_execute.invoke()
        deadline = time.monotonic() + 45
        while ui.is_busy and time.monotonic() < deadline:
            root.update()
            time.sleep(0.03)
        root.update()
        result = ui.last_result
        assert result is not None and result.output_path is not None, ui.diagnostics()
        assert result.validation.status is WorkbookStatus.VALIDATO
        assert not result.used_com
        assert not compare(task, result.output_path, source, original)
        ui.copy_diagnostics()
        assert "PASS sheet_data_and_totals" in root.clipboard_get()
        monkeypatch.setattr(
            "excelguard.copilot.gui_tab.filedialog.asksaveasfilename", lambda **kwargs: diagnostics
        )
        ui.export_diagnostics()
        assert "PASS originals_immutability" in diagnostics.read_text(encoding="utf-8")
    finally:
        root.destroy()
