"""Offline instruction document loader for TXT, Markdown, DOCX, and PDF."""

from __future__ import annotations

import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path

SUPPORTED_INSTRUCTION_EXTENSIONS = {".txt", ".md", ".markdown", ".docx", ".pdf"}

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


class DocumentLoadError(ValueError):
    """Raised when an attached instruction document cannot be read."""


@dataclass(frozen=True)
class LoadedDocument:
    path: Path
    format: str
    text: str
    char_count: int


def _read_text_with_fallback(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise DocumentLoadError(f"Impossibile decodificare il file di testo: {path.name}")


def _extract_paragraph_text(p_elem: ET.Element) -> str:
    parts: list[str] = []
    for node in p_elem.iter():
        tag = node.tag
        if tag == f"{{{_W_NS}}}t" and node.text:
            parts.append(node.text)
        elif tag == f"{{{_W_NS}}}tab":
            parts.append("\t")
        elif tag in (f"{{{_W_NS}}}br", f"{{{_W_NS}}}cr"):
            parts.append("\n")
    return "".join(parts).strip()


def _extract_docx_text(path: Path) -> str:
    try:
        with zipfile.ZipFile(path, "r") as zf:
            if "word/document.xml" not in zf.namelist():
                raise DocumentLoadError(
                    f"File DOCX non valido (word/document.xml assente): {path.name}"
                )
            xml_bytes = zf.read("word/document.xml")
    except zipfile.BadZipFile as exc:
        raise DocumentLoadError(f"File DOCX corrotto o non valido: {path.name}") from exc

    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError as exc:
        raise DocumentLoadError(f"XML DOCX non valido in {path.name}: {exc}") from exc

    body = root.find(f"{{{_W_NS}}}body")
    if body is None:
        return ""

    lines: list[str] = []
    for child in body:
        if child.tag == f"{{{_W_NS}}}p":
            txt = _extract_paragraph_text(child)
            if txt:
                lines.append(txt)
        elif child.tag == f"{{{_W_NS}}}tbl":
            for tr in child.findall(f"{{{_W_NS}}}tr"):
                cells: list[str] = []
                for tc in tr.findall(f"{{{_W_NS}}}tc"):
                    cell_parts = [
                        _extract_paragraph_text(p) for p in tc.findall(f".//{{{_W_NS}}}p")
                    ]
                    cell_text = " ".join(part for part in cell_parts if part).strip()
                    cells.append(cell_text)
                if any(cells):
                    lines.append(" | ".join(cells))

    return "\n".join(lines).strip()


def _extract_pdf_text(path: Path) -> str:
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        raise DocumentLoadError(
            "Libreria pypdf non installata: impossibile leggere documenti PDF."
        ) from exc

    try:
        reader = PdfReader(str(path))
        if reader.is_encrypted:
            raise DocumentLoadError(
                f"Il documento PDF è protetto da password/cifratura: {path.name}"
            )
        pages_text: list[str] = []
        for page in reader.pages:
            extracted = (page.extract_text() or "").strip()
            if extracted:
                pages_text.append(extracted)
        return "\n\n".join(pages_text).strip()
    except DocumentLoadError:
        raise
    except Exception as exc:
        raise DocumentLoadError(f"Impossibile leggere il PDF '{path.name}': {exc}") from exc


def load_instruction_document(path: Path) -> LoadedDocument:
    """Load and extract plain text from a TXT, Markdown, DOCX, or PDF instruction file."""
    doc_path = Path(path)
    if not doc_path.exists() or not doc_path.is_file():
        raise DocumentLoadError(f"File istruzioni non trovato: {doc_path}")

    ext = doc_path.suffix.lower()
    if ext not in SUPPORTED_INSTRUCTION_EXTENSIONS:
        supported = ", ".join(sorted(SUPPORTED_INSTRUCTION_EXTENSIONS))
        raise DocumentLoadError(
            f"Formato documento non supportato '{ext}'. Formati supportati: {supported}"
        )

    if ext in {".txt", ".md", ".markdown"}:
        text = _read_text_with_fallback(doc_path).strip()
        fmt = "markdown" if ext in {".md", ".markdown"} else "text"
    elif ext == ".docx":
        text = _extract_docx_text(doc_path)
        fmt = "docx"
    else:
        text = _extract_pdf_text(doc_path)
        fmt = "pdf"

    if not text:
        raise DocumentLoadError(
            f"Il documento '{doc_path.name}' non contiene testo estraibile "
            "(potrebbe essere vuoto o una scansione senza OCR)."
        )

    return LoadedDocument(path=doc_path, format=fmt, text=text, char_count=len(text))
