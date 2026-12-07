"""Local-first privacy shield for general-purpose AI Excel code generation and verification."""

from __future__ import annotations

import ast
import datetime as dt
import io
import re
import tokenize
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import openpyxl

from excelguard.copilot.groq_llm import _ERROR_REDACTIONS
from excelguard.copilot.models import WorkbookProfile
from excelguard.copilot.privacy import (
    _PRIVATE,
    Disclosure,
    PrivacyError,
    UnsafeProposal,
    _pseudonymized_rows,
)
from excelguard.copilot.profiler import MONTH_MAP, parse_date_value

_ALIAS_TOKEN = re.compile(r"\bEG_[A-Z]+\d+\b")
_SAFE_DIGEST_WORDS = frozenset(
    {
        "",
        "totale",
        "totale generale",
        "total",
        "grand total",
        "mese",
        "month",
        "anno",
        "year",
        "conteggio",
        "count",
        "media",
        "mean",
        "average",
        "somma",
        "sum",
        "ok",
        "errore",
        "error",
        "altro",
        "other",
        "sì",
        "si",
        "no",
        "yes",
        "n/a",
        "tbd",
        "da assegnare",
        "da definire",
    }
) | frozenset(MONTH_MAP.keys())
_WINDOWS_PATH_RE = re.compile(r"(?i)(?:[a-z]:\\|\\\\)[^\s'\"<>|]+")
_POSIX_PATH_RE = re.compile(r"/(?:home|users|tmp|var|mnt)/[^\s'\"<>|]+")


def _pattern(value: str) -> str:
    return rf"(?<!\w){re.escape(value)}(?!\w)"


def _replace_aliases_in_text(text: str, mapping: dict[str, str], *, strict: bool = False) -> str:
    def _sub(match: re.Match[str]) -> str:
        tok = match.group(0)
        if tok in mapping:
            return mapping[tok]
        if strict:
            raise UnsafeProposal(f"Segnaposto non riconosciuto nel codice generato: {tok}")
        return tok

    return _ALIAS_TOKEN.sub(_sub, text)


def _escape_fstring_segment(text: str, quote_char: str) -> str:
    escaped = text.replace("\\", "\\\\").replace("{", "{{").replace("}", "}}")
    if quote_char in escaped:
        escaped = escaped.replace(quote_char, f"\\{quote_char}")
    return escaped


def _transform_tokens(code: str, reverse: dict[str, str]) -> str:
    """Replace EG_* aliases inside Python string and comment tokens without breaking syntax."""
    lines = code.splitlines(keepends=True)
    if not lines:
        return code

    offsets: list[int] = [0]
    for line in lines:
        offsets.append(offsets[-1] + len(line))

    def to_offset(pos: tuple[int, int]) -> int:
        row, col = pos
        return offsets[row - 1] + col

    replacements: list[tuple[int, int, str]] = []
    fstring_stack: list[str] = []

    tokens = list(tokenize.generate_tokens(io.StringIO(code).readline))
    fstring_start_tok = getattr(tokenize, "FSTRING_START", -1)
    fstring_mid_tok = getattr(tokenize, "FSTRING_MIDDLE", -1)
    fstring_end_tok = getattr(tokenize, "FSTRING_END", -1)

    for tok in tokens:
        if tok.type == fstring_start_tok:
            quote = tok.string.lstrip("fFrRuU")
            fstring_stack.append(quote[0] if quote else '"')
        elif tok.type == fstring_end_tok:
            if fstring_stack:
                fstring_stack.pop()
        elif tok.type == fstring_mid_tok:
            if _ALIAS_TOKEN.search(tok.string):
                quote_char = fstring_stack[-1] if fstring_stack else '"'
                replaced = _replace_aliases_in_text(tok.string, reverse, strict=True)
                # Only re-escape newly substituted characters if raw unescaped quote appeared.
                if quote_char in replaced and f"\\{quote_char}" not in replaced:
                    replaced = _escape_fstring_segment(replaced, quote_char)
                replacements.append((to_offset(tok.start), to_offset(tok.end), replaced))
        elif tok.type == tokenize.STRING:
            if _ALIAS_TOKEN.search(tok.string):
                raw_prefix = tok.string[: len(tok.string) - len(tok.string.lstrip("bBrRuUfF"))]
                if "b" in raw_prefix.lower():
                    continue
                try:
                    decoded = ast.literal_eval(tok.string)
                except (SyntaxError, ValueError):
                    decoded = None
                if isinstance(decoded, str):
                    new_val = _replace_aliases_in_text(decoded, reverse, strict=True)
                    replacements.append((to_offset(tok.start), to_offset(tok.end), repr(new_val)))
        elif tok.type == tokenize.COMMENT:
            if _ALIAS_TOKEN.search(tok.string):
                new_comment = _replace_aliases_in_text(tok.string, reverse, strict=False)
                replacements.append((to_offset(tok.start), to_offset(tok.end), new_comment))

    if not replacements:
        return code

    out = code
    for start, end, text in reversed(replacements):
        out = out[:start] + text + out[end:]
    return out


@dataclass
class AssistantPrivacyShield:
    """Bidirectional alias shield + output digest sanitizer."""

    enabled: bool
    aliases: dict[str, str] = field(default_factory=dict)  # real_lower_or_exact -> alias
    exact_to_alias: dict[str, str] = field(default_factory=dict)
    reverse: dict[str, str] = field(default_factory=dict)  # alias -> real
    file_aliases: dict[str, str] = field(default_factory=dict)  # input_1.xlsx -> real filename

    def dealias_code(self, code: str) -> str:
        if not self.enabled:
            return code
        try:
            return _transform_tokens(code, self.reverse)
        except tokenize.TokenError:
            # Syntax error in generated code: let AST checker report the syntax error cleanly.
            return code

    def sanitize_feedback(self, text: str, staging_dir: Path | None = None) -> str:
        cleaned = str(text or "")
        if staging_dir is not None:
            cleaned = cleaned.replace(str(staging_dir), "[sandbox]")
            cleaned = cleaned.replace(str(staging_dir).replace("\\", "/"), "[sandbox]")
        cleaned = _WINDOWS_PATH_RE.sub("[path]", cleaned)
        cleaned = _POSIX_PATH_RE.sub("[path]", cleaned)
        cleaned = _ERROR_REDACTIONS.sub("[redacted]", cleaned)
        cleaned = _PRIVATE.sub("[redacted]", cleaned)

        if self.enabled and self.exact_to_alias:
            for real in sorted(self.exact_to_alias, key=len, reverse=True):
                if len(real) >= 2:
                    cleaned = re.sub(
                        _pattern(real), self.exact_to_alias[real], cleaned, flags=re.IGNORECASE
                    )
        if len(cleaned) > 3000:
            cleaned = cleaned[:2950] + "\n...[truncated]"
        return cleaned

    def _alias_text_or_keep_safe(self, text: str) -> str:
        if not self.enabled:
            return text
        key = text.strip().casefold()
        if key in self.aliases:
            return self.aliases[key]
        out = text
        for real in sorted(self.exact_to_alias, key=len, reverse=True):
            if len(real) >= 2:
                out = re.sub(_pattern(real), self.exact_to_alias[real], out, flags=re.IGNORECASE)
        return out

    def _sanitize_digest_cell(self, value: Any) -> Any:
        if value is None or isinstance(value, (bool, int, float)):
            return value
        if isinstance(value, (dt.datetime, dt.date)):
            return value.isoformat()[:10]
        text = str(value).strip()
        if not text:
            return ""
        if not self.enabled:
            return text[:120]
        if text.casefold() in self.aliases:
            return self.aliases[text.casefold()]
        if text.casefold() in _SAFE_DIGEST_WORDS:
            return text
        if parse_date_value(text) is not None or re.fullmatch(r"\d{4}-\d{2}", text):
            return text
        if _PRIVATE.search(text):
            return "<REDACTED>"
        return "<TEXT_CELL>"

    def build_output_digest(self, output_path: Path) -> dict[str, Any]:
        """Build a compact, privacy-safe summary of the generated Excel workbook."""
        wb_f = openpyxl.load_workbook(output_path, data_only=False)
        wb_v = openpyxl.load_workbook(output_path, data_only=True, read_only=True)
        sheets_digest: list[dict[str, Any]] = []
        try:
            for sname in wb_f.sheetnames[:10]:
                ws_f = wb_f[sname]
                ws_v = wb_v[sname]
                f_rows = [tuple(r) for r in ws_f.iter_rows(values_only=True)]
                v_rows = [tuple(r) for r in ws_v.iter_rows(values_only=True)]

                headers_raw = list(v_rows[0]) if v_rows else []
                headers = [
                    self._alias_text_or_keep_safe(str(h)) if h is not None else ""
                    for h in headers_raw[:20]
                ]
                formula_samples: list[dict[str, Any]] = []
                for r_idx, row in enumerate(f_rows, start=1):
                    for c_idx, val in enumerate(row[:20], start=1):
                        if isinstance(val, str) and val.startswith("="):
                            coord = f"{openpyxl.utils.get_column_letter(c_idx)}{r_idx}"
                            cached = (
                                v_rows[r_idx - 1][c_idx - 1]
                                if r_idx - 1 < len(v_rows) and c_idx - 1 < len(v_rows[r_idx - 1])
                                else None
                            )
                            formula_samples.append(
                                {
                                    "cell": coord,
                                    "formula": self._alias_text_or_keep_safe(val),
                                    "cached_value": self._sanitize_digest_cell(cached),
                                }
                            )
                            if len(formula_samples) >= 30:
                                break
                    if len(formula_samples) >= 30:
                        break

                indices = list(range(min(len(v_rows), 12)))
                if len(v_rows) > 12:
                    tail_start = max(12, len(v_rows) - 3)
                    indices.extend(range(tail_start, len(v_rows)))

                col_keys = [
                    h if h else f"col_{i + 1}" for i, h in enumerate(headers)
                ]
                preview_rows = [
                    {
                        "row": idx + 1,
                        **{
                            col_keys[idx_c]: self._sanitize_digest_cell(cell)
                            for idx_c, cell in enumerate(v_rows[idx][: len(col_keys)])
                        },
                    }
                    for idx in indices
                ]
                sheets_digest.append(
                    {
                        "sheet_name": self._alias_text_or_keep_safe(sname),
                        "row_count": len(v_rows),
                        "col_count": len(headers_raw),
                        "headers": headers,
                        "freeze_panes": str(ws_f.freeze_panes or ""),
                        "auto_filter": str(getattr(ws_f.auto_filter, "ref", "") or ""),
                        "native_pivot_count": len(ws_f._pivots),
                        "formulas": formula_samples,
                        "preview_rows": preview_rows,
                    }
                )
        finally:
            wb_f.close()
            wb_v.close()
        return {"sheets": sheets_digest}


def build_shield(
    instruction: str,
    profiles: list[WorkbookProfile],
    *,
    enabled: bool,
    disclosure: Disclosure = Disclosure.SCHEMA,
    authorize_sample: bool = False,
) -> tuple[AssistantPrivacyShield, str, list[dict[str, Any]]]:
    """Build workbook metadata manifest and pseudonymize external requests when enabled=True."""
    if enabled:
        if len(instruction) > 16_000:
            raise PrivacyError("Le istruzioni superano il limite di 16.000 caratteri.")
        if _PRIVATE.search(instruction) or _ALIAS_TOKEN.search(instruction):
            raise PrivacyError(
                "Istruzioni bloccate: rilevato possibile dato sensibile (percorso, email, "
                "chiave API o identificativo). Usa Ollama locale per dati riservati."
            )
        if disclosure is Disclosure.SAMPLE and not authorize_sample:
            raise PrivacyError("Autorizza esplicitamente l'invio del campione pseudonimizzato.")

    shield = AssistantPrivacyShield(enabled=enabled)
    counter = 0

    def get_alias(value: str, role: str) -> str:
        nonlocal counter
        cleaned = value.strip()
        key = cleaned.casefold()
        if key not in shield.aliases:
            counter += 1
            token = f"EG_{role}{counter}"
            shield.aliases[key] = token
            shield.exact_to_alias[cleaned] = token
            shield.reverse[token] = cleaned
        return shield.aliases[key]

    manifest: list[dict[str, Any]] = []
    terms_to_mask: set[str] = set()

    for idx, profile in enumerate(profiles, start=1):
        file_alias = f"input_{idx}.xlsx"
        shield.file_aliases[file_alias] = profile.path.name
        if enabled:
            terms_to_mask.add(profile.path.name)
            terms_to_mask.add(profile.path.stem)
            shield.aliases[profile.path.name.casefold()] = file_alias
            shield.exact_to_alias[profile.path.name] = file_alias

        wb_entry: dict[str, Any] = {
            "input_index": idx - 1,
            "file": file_alias if enabled else profile.path.name,
            "selected_sheet": (
                get_alias(profile.selected_sheet, "S")
                if (enabled and profile.selected_sheet)
                else profile.selected_sheet
            ),
            "sheets": [],
        }

        wb_ro = openpyxl.load_workbook(profile.path, read_only=True, data_only=False)
        try:
            for sheet in profile.sheets:
                sheet_out = get_alias(sheet.name, "S") if enabled else sheet.name
                if enabled:
                    terms_to_mask.add(sheet.name)
                has_formulas = False
                if sheet.name in wb_ro.sheetnames:
                    ws = wb_ro[sheet.name]
                    for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
                        if r_idx > 25:
                            break
                        if any(isinstance(v, str) and v.startswith("=") for v in row):
                            has_formulas = True
                            break

                cols_out: list[dict[str, Any]] = []
                for col in sheet.columns:
                    col_out = get_alias(col.name, "C") if enabled else col.name
                    if enabled:
                        terms_to_mask.add(col.name)
                    col_info: dict[str, Any] = {
                        "name": col_out,
                        "type": col.inferred_type,
                        "non_null_count": col.non_null_count,
                        "undefined_count": col.undefined_count,
                    }
                    if col.years:
                        col_info["years"] = list(col.years)
                    if enabled:
                        mentioned_vals = []
                        for val in col.distinct_values:
                            if (
                                len(val) > 1
                                and re.search(_pattern(val), instruction, re.I)
                                and not re.fullmatch(r"\d+(?:[.,]\d+)?", val)
                                and parse_date_value(val) is None
                            ):
                                terms_to_mask.add(val)
                                mentioned_vals.append(get_alias(val, "V"))
                        if mentioned_vals:
                            col_info["referenced_values"] = mentioned_vals[:15]
                    else:
                        if col.inferred_type == "category" or len(col.distinct_values) <= 12:
                            col_info["distinct_values"] = list(col.distinct_values[:12])
                    cols_out.append(col_info)

                sheet_entry: dict[str, Any] = {
                    "name": sheet_out,
                    "header_row": sheet.header_row,
                    "data_rows": sheet.row_count,
                    "has_formulas": has_formulas,
                    "columns": cols_out,
                }
                if enabled:
                    if disclosure is Disclosure.SYNTHETIC and sheet.columns:
                        sheet_entry["sample_rows"] = [
                            {
                                get_alias(c.name, "C"): (
                                    f"2060-01-0{r + 1}"
                                    if c.inferred_type == "date"
                                    else 100 + r
                                    if c.inferred_type == "number"
                                    else f"synth_{get_alias(c.name, 'C')}_{r % 2 + 1}"
                                )
                                for c in sheet.columns[:8]
                            }
                            for r in range(3)
                        ]
                    elif disclosure is Disclosure.SAMPLE and sheet.columns:
                        sheet_entry["sample_rows"] = _pseudonymized_rows(
                            profile,
                            sheet,
                            sheet.columns[:6],
                            lambda v, r: get_alias(v, r),
                        )
                else:
                    # Local Ollama: provide up to 5 real sample rows for full context
                    if sheet.name in wb_ro.sheetnames and sheet.columns:
                        ws = wb_ro[sheet.name]
                        sample_rows = []
                        for row in ws.iter_rows(
                            min_row=sheet.header_row + 1,
                            max_row=sheet.header_row + 5,
                            max_col=min(12, len(sheet.columns)),
                            values_only=True,
                        ):
                            if any(v is not None for v in row):
                                sample_rows.append(
                                    {
                                        col.name: (
                                            v.isoformat()[:10]
                                            if isinstance(v, (dt.datetime, dt.date))
                                            else v
                                        )
                                        for col, v in zip(sheet.columns[:12], row, strict=False)
                                    }
                                )
                        if sample_rows:
                            sheet_entry["sample_rows"] = sample_rows

                wb_entry["sheets"].append(sheet_entry)
        finally:
            wb_ro.close()

        manifest.append(wb_entry)

    masked_instruction = instruction
    if enabled and terms_to_mask:
        ordered = sorted((t for t in terms_to_mask if t.strip()), key=len, reverse=True)
        for term in ordered:
            key = term.strip().casefold()
            if key in shield.aliases:
                masked_instruction = re.sub(
                    _pattern(term), shield.aliases[key], masked_instruction, flags=re.IGNORECASE
                )

    return shield, masked_instruction, manifest
