"""Real GUI End-to-End Acceptance Tests for ExcelGuard v0.2 Local Excel Copilot."""

from __future__ import annotations

import datetime as dt
import subprocess
import sys
import time
import tkinter as tk
import zipfile
from pathlib import Path

import openpyxl
import pytest

from excelguard.gui import ExcelGuardApp
from excelguard.models import WorkbookStatus
from excelguard.ooxml_inspector import sha256_file


def _build_acceptance_workbook(path: Path) -> Path:
    """Create the synthetic acceptance workbook with categories, months, undefined dates,
    excluded periods, and configurable multipliers.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Piano_Aperture"
    ws.append(["Negozio", "Categoria", "Data_Apertura", "Quantita", "Moltiplicatore"])
    rows = [
        ("Store_01", "Nuova Apertura", dt.date(2025, 1, 15), 2, 3),
        ("Store_02", "Nuova Apertura", dt.date(2025, 1, 22), 1, 3),
        ("Store_03", "Restyling", dt.date(2025, 2, 10), 4, 2),
        ("Store_04", "Chiusura", dt.date(2025, 2, 18), 5, 1),
        ("Store_05", "Nuova Apertura", dt.date(2024, 11, 5), 3, 3),
        ("Store_06", "Restyling", dt.date(2024, 12, 20), 2, 2),
        ("Store_07", "Nuova Apertura", None, 2, 3),
        ("Store_08", "Restyling", "Da definire", 3, 2),
        ("Store_09", "Nuova Apertura", "TBD", 1, 3),
        ("Store_10", "Chiusura", "TBD", 4, 1),
        ("Store_11", "Restyling", dt.date(2025, 3, 8), 5, 2),
    ]
    for r in rows:
        ws.append(list(r))
    wb.save(path)
    wb.close()
    return path


def _write_docx_instructions(path: Path, lines: list[str]) -> None:
    content_types = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="word/document.xml"/>'
        "</Relationships>"
    )
    p_xml = "".join(f"<w:p><w:r><w:t>{ln}</w:t></w:r></w:p>" for ln in lines)
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{p_xml}</w:body></w:document>"
    )
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", doc_xml)


def _write_pdf_instructions(path: Path, lines: list[str]) -> None:
    cmds = ["BT", "/F1 12 Tf", "50 750 Td", "16 TL"]
    for idx, line in enumerate(lines):
        esc = line.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        cmds.append(f"({esc}) Tj" if idx == 0 else f"T* ({esc}) Tj")
    cmds.append("ET")
    stream = "\n".join(cmds).encode("latin-1")
    objs = [
        b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n",
        b"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n",
        b"3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
        b"/Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>\nendobj\n",
        f"4 0 obj\n<< /Length {len(stream)} >>\nstream\n".encode("ascii")
        + stream
        + b"\nendstream\nendobj\n",
        b"5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n",
    ]
    out = bytearray(b"%PDF-1.4\n")
    offs = [0]
    for o in objs:
        offs.append(len(out))
        out.extend(o)
    xref = len(out)
    out.extend(f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode("ascii"))
    for off in offs[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode("ascii"))
    out.extend(
        f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode(
            "ascii"
        )
    )
    path.write_bytes(bytes(out))


def _wait_copilot(app: ExcelGuardApp, timeout: float = 15.0) -> None:
    deadline = time.perf_counter() + timeout
    while app.copilot.is_busy and time.perf_counter() < deadline:
        app.pump_events()
        time.sleep(0.02)
    app.pump_events()


def _verify_generated_workbook(
    output_path: Path,
    *,
    expected_filtered_stores: list[str],
    expected_groups: list[tuple[str, int, float, float]],
) -> None:
    """Independently open output_path and verify filtered records, monthly summary,
    undefined-date group, calculated quantities, Totals formulas, and formatting.
    """
    wb_f = openpyxl.load_workbook(output_path, data_only=False)
    wb_v = openpyxl.load_workbook(output_path, data_only=True)
    try:
        assert "Record_Filtrati" in wb_f.sheetnames
        assert "Riepilogo_Mensile" in wb_f.sheetnames

        ws_det = wb_f["Record_Filtrati"]
        det_rows = list(ws_det.iter_rows(values_only=True))
        actual_stores = [r[0] for r in det_rows[1:]]
        assert actual_stores == expected_filtered_stores
        # Calculated column on detail rows contains real Excel formula
        assert isinstance(det_rows[1][5], str) and det_rows[1][5].startswith("=")

        ws_sum_f = wb_f["Riepilogo_Mensile"]
        ws_sum_v = wb_v["Riepilogo_Mensile"]
        sum_rows_f = list(ws_sum_f.iter_rows(values_only=True))
        sum_rows_v = list(ws_sum_v.iter_rows(values_only=True))

        # Check formatting: header navy fill, frozen panes, undefined row amber fill
        assert ws_sum_f.freeze_panes == "A2"
        assert ws_sum_f["A1"].font.bold is True
        assert ws_sum_f["A1"].fill.start_color.rgb.endswith("1E3A8A")

        # Group rows match independent expectations
        for idx, (exp_grp, exp_cnt, exp_calc, exp_base) in enumerate(expected_groups, start=1):
            row_v = sum_rows_v[idx]
            assert row_v[0] == exp_grp
            assert row_v[1] == exp_cnt
            assert abs(float(row_v[2]) - exp_calc) < 1e-6
            assert abs(float(row_v[3]) - exp_base) < 1e-6

        # Undefined-date group row is highlighted in amber (#FEF3C7)
        undef_row_idx = len(expected_groups) + 1
        assert ws_sum_f.cell(row=undef_row_idx, column=1).fill.start_color.rgb.endswith("FEF3C7")

        # Totals row uses live Excel =SUM(...) formulas
        tot_row_f = sum_rows_f[len(expected_groups) + 1]
        assert tot_row_f[0] == "Totale"
        assert tot_row_f[1] == f"=SUM(B2:B{len(expected_groups) + 1})"
        assert tot_row_f[2] == f"=SUM(C2:C{len(expected_groups) + 1})"
        assert tot_row_f[3] == f"=SUM(D2:D{len(expected_groups) + 1})"
    finally:
        wb_f.close()
        wb_v.close()


def run_acceptance_gui_suite(tmp_path: Path) -> None:
    wb_path = _build_acceptance_workbook(tmp_path / "aperture_sintetiche.xlsx")
    orig_sha = sha256_file(wb_path)
    out_dir = tmp_path / "copilot_out"
    wf_dir = tmp_path / "workflows"

    # Independently expected results for Workflow A (using workbook's Moltiplicatore column)
    expected_stores = [
        "Store_01",
        "Store_02",
        "Store_03",
        "Store_07",
        "Store_08",
        "Store_09",
        "Store_11",
    ]
    expected_groups_a = [
        ("2025-01", 2, 9.0, 3.0),
        ("2025-02", 1, 8.0, 4.0),
        ("2025-03", 1, 10.0, 5.0),
        ("Date non definite", 3, 15.0, 6.0),
    ]

    # Independently expected results for Workflow B (using instruction-configured multipliers:
    # Nuova Apertura = 4, Restyling = 2.5)
    # Store_01: 2*4=8, Store_02: 1*4=4 -> 2025-01: 12
    # Store_03: 4*2.5=10 -> 2025-02: 10
    # Store_11: 5*2.5=12.5 -> 2025-03: 12.5
    # Store_07: 2*4=8, Store_08: 3*2.5=7.5, Store_09: 1*4=4 -> Date non definite: 19.5
    expected_groups_b = [
        ("2025-01", 2, 12.0, 3.0),
        ("2025-02", 1, 10.0, 4.0),
        ("2025-03", 1, 12.5, 5.0),
        ("Date non definite", 3, 19.5, 6.0),
    ]

    docx_path = tmp_path / "istruzioni_copilot.docx"
    _write_docx_instructions(
        docx_path,
        [
            "Filtra solo le categorie Nuova Apertura e Restyling, escludi Chiusura.",
            "Escludi il periodo 2024 e includi le date non definite in un gruppo dedicato.",
            "Usa moltiplicatori: Nuova Apertura = 4, Restyling = 2.5.",
            "Calcola le quantità con il moltiplicatore, genera i record filtrati "
            "e crea un riepilogo mensile formattato.",
        ],
    )

    pdf_path = tmp_path / "istruzioni_copilot.pdf"
    _write_pdf_instructions(
        pdf_path,
        [
            "Filtra solo le categorie Nuova Apertura e Restyling, escludi il periodo 2024.",
            "Includi le date non definite in un gruppo dedicato.",
            "Usa moltiplicatori: Nuova Apertura = 4, Restyling = 2.5.",
            "Calcola le quantita e crea i record filtrati con riepilogo mensile formattato.",
        ],
    )

    root = tk.Tk()
    root.withdraw()
    try:
        app = ExcelGuardApp(root)
        app.workspace_notebook.select(app.tab_copilot_ws)
        app.copilot.workflows_dir = wf_dir
        app.copilot.set_workbooks([wb_path])
        app.copilot.set_output_dir(out_dir)

        # ---- Workflow A: Natural Language inside Desktop GUI ----
        app.copilot.set_instruction_text(
            "Filtra solo le categorie Nuova Apertura e Restyling, escludi Chiusura e "
            "escludi il periodo 2024. Includi le date non definite in un gruppo dedicato. "
            "Calcola le quantità con il moltiplicatore, genera i record filtrati e "
            "crea un riepilogo mensile formattato."
        )
        plan_a = app.copilot.preview_plan()
        assert plan_a is not None
        assert not plan_a.has_blocking_ambiguities
        assert len(app.copilot.tree_plan.get_children()) >= 4

        assert app.copilot.start_execute(use_com=False) is True
        _wait_copilot(app)
        assert not app.copilot.is_busy
        res_a = app.copilot.last_result
        assert res_a is not None
        assert res_a.validation.status == WorkbookStatus.VALIDATO
        assert res_a.output_path is not None and res_a.output_path.exists()
        assert len(app.copilot.tree_results.get_children()) == 4
        assert len(app.copilot.tree_validation.get_children()) >= 4

        _verify_generated_workbook(
            res_a.output_path,
            expected_filtered_stores=expected_stores,
            expected_groups=expected_groups_a,
        )

        # Save workflow via GUI helper, reload it, and re-run without manual JSON editing
        saved_wf = app.copilot.save_current_workflow("Aperture Mensili")
        assert saved_wf is not None and saved_wf.exists()
        app.copilot.set_instruction_text("")
        reloaded_plan = app.copilot.load_workflow_by_path(saved_wf)
        assert reloaded_plan is not None
        assert app.copilot.start_execute(use_com=False) is True
        _wait_copilot(app)
        assert app.copilot.last_result is not None
        assert app.copilot.last_result.validation.status == WorkbookStatus.VALIDATO

        # ---- Workflow B1: Attached DOCX document inside Desktop GUI ----
        app.copilot.set_instruction_text("")
        assert app.copilot.attach_instruction_document(docx_path) is True
        plan_b1 = app.copilot.preview_plan()
        assert plan_b1 is not None and not plan_b1.has_blocking_ambiguities
        assert app.copilot.start_execute(use_com=False) is True
        _wait_copilot(app)
        res_b1 = app.copilot.last_result
        assert res_b1 is not None and res_b1.output_path is not None
        assert res_b1.validation.status == WorkbookStatus.VALIDATO
        _verify_generated_workbook(
            res_b1.output_path,
            expected_filtered_stores=expected_stores,
            expected_groups=expected_groups_b,
        )

        # ---- Workflow B2: Attached PDF document inside Desktop GUI ----
        app.copilot.clear_attached_document()
        assert app.copilot.attach_instruction_document(pdf_path) is True
        plan_b2 = app.copilot.preview_plan()
        assert plan_b2 is not None and not plan_b2.has_blocking_ambiguities
        assert app.copilot.start_execute(use_com=False) is True
        _wait_copilot(app)
        res_b2 = app.copilot.last_result
        assert res_b2 is not None and res_b2.output_path is not None
        assert res_b2.validation.status == WorkbookStatus.VALIDATO
        _verify_generated_workbook(
            res_b2.output_path,
            expected_filtered_stores=expected_stores,
            expected_groups=expected_groups_b,
        )

        # Original workbook untouched byte-for-byte
        assert sha256_file(wb_path) == orig_sha
    finally:
        root.destroy()


@pytest.mark.gui
def test_copilot_gui_acceptance_natural_language_and_attached_docs(tmp_path: Path) -> None:
    """Run real Tkinter Copilot acceptance suite in an isolated Python process
    so Tcl/Tk 8.6 interpreter state does not conflict with other GUI tests on Windows.
    """
    code = (
        "from pathlib import Path; "
        "import sys; "
        f"sys.path.insert(0, {str(Path(__file__).resolve().parent)!r}); "
        "from test_copilot_acceptance_gui import run_acceptance_gui_suite; "
        f"run_acceptance_gui_suite(Path({str(tmp_path)!r}))"
    )
    res = subprocess.run(
        [sys.executable, "-c", code],
        capture_output=True,
        text=True,
        timeout=45,
        check=False,
    )
    assert res.returncode == 0, f"STDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}"
