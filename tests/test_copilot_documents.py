"""Tests for Copilot offline instruction document loaders (TXT, MD, DOCX, PDF)."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

from excelguard.copilot.document_loader import DocumentLoadError, load_instruction_document


def _write_minimal_docx(
    path: Path, paragraphs: list[str], table_rows: list[list[str]] | None = None
) -> None:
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
    p_xml = "".join(
        f"<w:p><w:r><w:t>{p}</w:t></w:r></w:p>" for p in paragraphs
    )
    tbl_xml = ""
    if table_rows:
        rows_xml = "".join(
            "<w:tr>"
            + "".join(f"<w:tc><w:p><w:r><w:t>{cell}</w:t></w:r></w:p></w:tc>" for cell in row)
            + "</w:tr>"
            for row in table_rows
        )
        tbl_xml = f"<w:tbl>{rows_xml}</w:tbl>"

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{p_xml}{tbl_xml}</w:body></w:document>"
    )
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", doc_xml)


def _write_minimal_pdf(path: Path, text_lines: list[str]) -> None:
    """Create a valid single-page PDF 1.4 containing ASCII text lines."""
    stream_cmds = ["BT", "/F1 12 Tf", "50 750 Td", "16 TL"]
    for idx, line in enumerate(text_lines):
        escaped = line.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        if idx == 0:
            stream_cmds.append(f"({escaped}) Tj")
        else:
            stream_cmds.append(f"T* ({escaped}) Tj")
    stream_cmds.append("ET")
    stream_bytes = "\n".join(stream_cmds).encode("latin-1")

    objs = [
        b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n",
        b"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n",
        b"3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
        b"/Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>\nendobj\n",
        f"4 0 obj\n<< /Length {len(stream_bytes)} >>\nstream\n".encode("ascii")
        + stream_bytes
        + b"\nendstream\nendobj\n",
        b"5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n",
    ]
    out = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objs:
        offsets.append(len(out))
        out.extend(obj)
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode("ascii"))
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode("ascii"))
    out.extend(
        f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode(
            "ascii"
        )
    )
    path.write_bytes(bytes(out))


def test_load_txt_and_markdown_documents(tmp_path: Path) -> None:
    txt_file = tmp_path / "instr.txt"
    txt_file.write_text("Filtra solo Nuova Apertura.\nRaggruppa per mese.", encoding="utf-8")
    loaded_txt = load_instruction_document(txt_file)
    assert loaded_txt.format == "text"
    assert "Nuova Apertura" in loaded_txt.text

    md_file = tmp_path / "instr.md"
    md_file.write_text("# Regole\n- Exclude 2024\n- Monthly summary", encoding="utf-8")
    loaded_md = load_instruction_document(md_file)
    assert loaded_md.format == "markdown"
    assert "Monthly summary" in loaded_md.text


def test_load_docx_document_with_table(tmp_path: Path) -> None:
    docx_file = tmp_path / "instructions.docx"
    _write_minimal_docx(
        docx_file,
        paragraphs=["Filtra Nuova Apertura e Restyling.", "Escludi il periodo 2024."],
        table_rows=[["Categoria", "Moltiplicatore"], ["Nuova Apertura", "3"]],
    )
    loaded = load_instruction_document(docx_file)
    assert loaded.format == "docx"
    assert "Nuova Apertura e Restyling" in loaded.text
    assert "Nuova Apertura | 3" in loaded.text


def test_load_pdf_document(tmp_path: Path) -> None:
    pdf_file = tmp_path / "instructions.pdf"
    _write_minimal_pdf(
        pdf_file,
        [
            "Filter only Nuova Apertura and Restyling.",
            "Exclude period 2024 and include undefined dates.",
            "Monthly summary with calculated quantities.",
        ],
    )
    loaded = load_instruction_document(pdf_file)
    assert loaded.format == "pdf"
    assert "Nuova Apertura" in loaded.text
    assert "Monthly summary" in loaded.text


def test_document_loader_errors(tmp_path: Path) -> None:
    with pytest.raises(DocumentLoadError):
        load_instruction_document(tmp_path / "missing.txt")

    bad_ext = tmp_path / "instr.csv"
    bad_ext.write_text("a,b", encoding="utf-8")
    with pytest.raises(DocumentLoadError):
        load_instruction_document(bad_ext)

    empty_txt = tmp_path / "empty.txt"
    empty_txt.write_text("   \n  ", encoding="utf-8")
    with pytest.raises(DocumentLoadError):
        load_instruction_document(empty_txt)
