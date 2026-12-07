"""Tests for pure-Python OOXML inspector, SHA-256, encryption, and pivot XML parsing."""

from __future__ import annotations

from pathlib import Path

import openpyxl
from openpyxl.workbook.defined_name import DefinedName

from excelguard.ooxml_inspector import OLE2_MAGIC, inspect_workbook_ooxml, sha256_file


def test_sha256_and_basic_ooxml_inspection(tmp_path: Path) -> None:
    p = tmp_path / "sample.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Dati"
    ws["A1"] = "Test"
    ws["B1"] = 10
    ws["C1"] = "=B1*2"
    wb.defined_names.add(DefinedName("MyRef", attr_text="Dati!$B$1"))
    wb.save(p)
    wb.close()

    digest = sha256_file(p)
    assert len(digest) == 64

    insp = inspect_workbook_ooxml(p)
    assert insp.is_valid_zip
    assert insp.format_supported
    assert not insp.is_encrypted
    assert insp.sheets == ("Dati",)
    assert insp.defined_names.get("MyRef") == "Dati!$B$1"
    assert insp.cells["Dati"]["A1"].value == "Test"
    assert insp.cells["Dati"]["C1"].formula == "=B1*2"
    assert insp.is_simple_xlsx


def test_corrupted_zip_and_incomplete_ooxml(tmp_path: Path) -> None:
    bad = tmp_path / "corrupt.xlsx"
    bad.write_bytes(b"not a valid zip file at all")
    insp = inspect_workbook_ooxml(bad)
    assert not insp.is_valid_zip
    assert insp.format_supported
    assert insp.error_message is not None


def test_encrypted_ole2_detection(tmp_path: Path) -> None:
    enc = tmp_path / "encrypted.xlsx"
    enc.write_bytes(OLE2_MAGIC + b"\x00" * 64)
    insp = inspect_workbook_ooxml(enc)
    assert insp.is_encrypted
    assert not insp.is_valid_zip
    assert "crittografia" in (insp.error_message or "").lower()


def test_unsupported_extension(tmp_path: Path) -> None:
    xls = tmp_path / "legacy.xls"
    xls.write_bytes(OLE2_MAGIC + b"\x00" * 32)
    insp = inspect_workbook_ooxml(xls)
    assert not insp.format_supported
