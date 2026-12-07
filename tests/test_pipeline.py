"""End-to-end pipeline tests: immutability, idempotency, rollback, corruption, offline."""

from __future__ import annotations

import socket
import tempfile
from pathlib import Path

import openpyxl

from excelguard.models import RulesConfig, WorkbookStatus
from excelguard.ooxml_inspector import OLE2_MAGIC, sha256_file
from excelguard.pipeline import process_workbook
from excelguard.rules import load_rules


def test_clean_workbook_is_byte_identical_and_idempotent(tmp_path: Path) -> None:
    src = tmp_path / "clean.xlsx"
    out_dir = tmp_path / "out"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Budget"
    ws.append(["Voce", "A", "B", "Tot"])
    for r in range(2, 7):
        ws.append([f"V{r}", r, r * 2, f"=B{r}+C{r}"])
    wb.save(src)
    wb.close()

    orig_sha = sha256_file(src)
    rep1 = process_workbook(src, out_dir, use_com=False)
    assert rep1.status == WorkbookStatus.GIA_CORRETTO
    assert rep1.output_sha256 == orig_sha
    assert sha256_file(src) == orig_sha

    # Run again on the published output -> still GIA_CORRETTO and byte-identical!
    out_dir2 = tmp_path / "out2"
    rep2 = process_workbook(rep1.output_path, out_dir2, use_com=False)
    assert rep2.status == WorkbookStatus.GIA_CORRETTO
    assert rep2.output_sha256 == orig_sha


def test_value_fix_and_manual_review_isolation(tmp_path: Path) -> None:
    rules_file = tmp_path / "rules.json"
    rules_file.write_text(
        """
        {
          "data_validations": [
            {"sheet": "Inv", "column": "A", "trim_whitespace": true, "normalize_case": "upper"},
            {"sheet": "Inv", "column": "B", "value_type": "integer", "min": 0, "max": 100}
          ]
        }
        """,
        encoding="utf-8",
    )
    rules = load_rules(rules_file)

    src = tmp_path / "inv.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Inv"
    ws.append(["Cod", "Qta"])
    ws.append(["  x1 ", 10])
    ws.append(["X2", -3])  # invalid -> REVISIONE_MANUALE
    wb.save(src)
    wb.close()

    orig_sha = sha256_file(src)
    rep = process_workbook(src, tmp_path / "out", rules=rules, use_com=False)
    assert sha256_file(src) == orig_sha
    assert rep.status == WorkbookStatus.REVISIONE_MANUALE
    assert rep.output_path is not None
    assert len(rep.changes) == 1
    assert rep.changes[0].after == "X1"

    # Anti-overwrite creates _v1 on second run
    rep_v1 = process_workbook(src, tmp_path / "out", rules=rules, use_com=False)
    assert rep_v1.output_path is not None
    assert rep_v1.output_path.name == "inv_v1.xlsx"


def test_corrupted_encrypted_and_unsupported_workbooks(tmp_path: Path) -> None:
    corrupt = tmp_path / "bad.xlsx"
    corrupt.write_bytes(b"corrupted-bytes")
    rep_bad = process_workbook(corrupt, tmp_path / "out", use_com=False)
    assert rep_bad.status == WorkbookStatus.ERRORE
    assert rep_bad.output_path is None

    enc = tmp_path / "enc.xlsx"
    enc.write_bytes(OLE2_MAGIC + b"\x00" * 64)
    rep_enc = process_workbook(enc, tmp_path / "out", use_com=False)
    assert rep_enc.status == WorkbookStatus.ERRORE
    assert rep_enc.output_path is None

    xls = tmp_path / "old.xls"
    xls.write_bytes(OLE2_MAGIC + b"\x00" * 64)
    rep_xls = process_workbook(xls, tmp_path / "out", use_com=False)
    assert rep_xls.status == WorkbookStatus.ERRORE
    assert rep_xls.output_path is None


def test_rollback_cleans_temp_dir_and_preserves_original_on_fixer_crash(tmp_path: Path) -> None:
    src = tmp_path / "broken_f.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "F"
    ws.append(["A", "B", "C"])
    for r in range(2, 8):
        ws.append([r, 2, None if r == 5 else f"=A{r}*B{r}"])
    wb.save(src)
    wb.close()

    orig_sha = sha256_file(src)
    before_eg_dirs = set(Path(tempfile.gettempdir()).glob("eg_*"))

    def crashing_fixer(_work_copy: Path, _plan) -> list:
        raise RuntimeError("Simulated COM failure")

    rep = process_workbook(
        src,
        tmp_path / "out",
        use_com=True,
        custom_com_fixer=crashing_fixer,
    )
    after_eg_dirs = set(Path(tempfile.gettempdir()).glob("eg_*"))

    assert rep.status == WorkbookStatus.ERRORE
    assert rep.output_path is None
    assert sha256_file(src) == orig_sha
    assert before_eg_dirs == after_eg_dirs


def test_offline_no_network_calls(tmp_path: Path, monkeypatch) -> None:
    def fail_connect(*_args, **_kwargs):
        raise AssertionError("ExcelGuard must not open network connections!")

    monkeypatch.setattr(socket, "create_connection", fail_connect)

    src = tmp_path / "clean_net.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "OK"
    wb.save(src)
    wb.close()

    rep = process_workbook(src, tmp_path / "out", rules=RulesConfig(), use_com=False)
    assert rep.status == WorkbookStatus.GIA_CORRETTO
