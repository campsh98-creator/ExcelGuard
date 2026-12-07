"""End-to-end tests for the Italian Tkinter desktop GUI and launcher."""

from __future__ import annotations

import importlib.util
import time
import tkinter as tk
from pathlib import Path

import openpyxl
import pytest

from excelguard.gui import ExcelGuardApp


@pytest.mark.gui
def test_gui_end_to_end_workflow_and_report_export(tmp_path: Path) -> None:
    in_dir = tmp_path / "in"
    out_dir = tmp_path / "out"
    in_dir.mkdir()

    wb1 = openpyxl.Workbook()
    ws1 = wb1.active
    ws1.title = "Budget"
    ws1["A1"] = "OK"
    wb1.save(in_dir / "clean.xlsx")
    wb1.close()

    rules_file = tmp_path / "rules.json"
    rules_file.write_text(
        """
        {
          "data_validations": [
            {"sheet": "Inv", "column": "A", "trim_whitespace": true, "normalize_case": "upper"},
            {"sheet": "Inv", "column": "B", "value_type": "integer", "min": 0}
          ]
        }
        """,
        encoding="utf-8",
    )

    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.title = "Inv"
    ws2.append(["Cod", "Qta"])
    ws2.append(["  abc ", 10])
    ws2.append(["DEF", -2])
    wb2.save(in_dir / "inv.xlsx")
    wb2.close()

    root = tk.Tk()
    root.withdraw()
    try:
        app = ExcelGuardApp(root)
        app.set_inputs([in_dir])
        app.set_output_dir(out_dir)
        app.set_rules_path(rules_file)

        # Step 1: Analizza
        assert app.start_analyze() is True
        deadline = time.perf_counter() + 15.0
        while app.is_busy and time.perf_counter() < deadline:
            app.pump_events()
            time.sleep(0.02)
        app.pump_events()

        assert not app.is_busy
        assert len(app.last_analyses) == 2
        assert app.kpi_vars["analizzati"].get() == "2"

        # Step 2: Correggi e Valida (non-COM path for simple xlsx speed)
        assert app.start_repair(use_com=False) is True
        deadline = time.perf_counter() + 15.0
        while app.is_busy and time.perf_counter() < deadline:
            app.pump_events()
            time.sleep(0.02)
        app.pump_events()

        assert not app.is_busy
        assert app.last_summary is not None
        assert app.kpi_vars["gia_corretti"].get() == "1"
        assert app.kpi_vars["revisione"].get() == "1"
        assert len(app.tree_summary.get_children()) == 2
        assert len(app.tree_changes.get_children()) == 1

        # Step 3: Export report
        exported = app.export_report(target_dir=out_dir, interactive=False)
        assert exported is not None
        md_path, json_path = exported
        assert md_path.exists()
        assert json_path.exists()
    finally:
        root.destroy()


@pytest.mark.gui
def test_launcher_script_importable() -> None:
    launcher = Path(__file__).resolve().parent.parent / "scripts" / "launch_gui.pyw"
    assert launcher.exists()
    spec = importlib.util.spec_from_file_location("launch_gui", launcher)
    assert spec is not None and spec.loader is not None
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    assert callable(mod.main)
