"""Read-only workbook profiler, bilingual column resolver, and date parser."""

from __future__ import annotations

import datetime as dt
import re
import unicodedata
from dataclasses import replace
from pathlib import Path
from typing import Any

import openpyxl

from excelguard.copilot.models import ColumnProfile, SheetProfile, WorkbookProfile
from excelguard.ooxml_inspector import sha256_file

UNDEFINED_TOKENS: frozenset[str] = frozenset(
    {
        "",
        "tbd",
        "n/d",
        "nd",
        "n/a",
        "na",
        "da definire",
        "non definita",
        "non definito",
        "indefinita",
        "indefinito",
        "undefined",
        "unknown",
        "none",
        "null",
        "-",
        "?",
    }
)

MONTH_MAP: dict[str, int] = {
    "gennaio": 1,
    "gen": 1,
    "january": 1,
    "jan": 1,
    "febbraio": 2,
    "feb": 2,
    "february": 2,
    "marzo": 3,
    "mar": 3,
    "march": 3,
    "aprile": 4,
    "apr": 4,
    "april": 4,
    "maggio": 5,
    "mag": 5,
    "may": 5,
    "giugno": 6,
    "giu": 6,
    "june": 6,
    "jun": 6,
    "luglio": 7,
    "lug": 7,
    "july": 7,
    "jul": 7,
    "agosto": 8,
    "ago": 8,
    "august": 8,
    "aug": 8,
    "settembre": 9,
    "set": 9,
    "september": 9,
    "sep": 9,
    "sept": 9,
    "ottobre": 10,
    "ott": 10,
    "october": 10,
    "oct": 10,
    "novembre": 11,
    "nov": 11,
    "november": 11,
    "dicembre": 12,
    "dic": 12,
    "december": 12,
    "dec": 12,
}

_BILINGUAL_EQUIV: dict[str, set[str]] = {
    "categoria": {"categoria", "category", "tipo", "type"},
    "category": {"categoria", "category", "tipo", "type"},
    "data": {"data", "date", "periodo", "period", "mese", "month"},
    "date": {"data", "date", "periodo", "period", "mese", "month"},
    "quantita": {"quantita", "quantity", "qty", "qta", "unita", "units"},
    "quantity": {"quantita", "quantity", "qty", "qta", "unita", "units"},
    "moltiplicatore": {"moltiplicatore", "multiplier", "coefficiente", "factor"},
    "multiplier": {"moltiplicatore", "multiplier", "coefficiente", "factor"},
    "importo": {"importo", "amount", "valore", "value", "totale", "total"},
    "amount": {"importo", "amount", "valore", "value", "totale", "total"},
    "totale": {"totale", "total", "importo", "amount"},
    "total": {"totale", "total", "importo", "amount"},
    "negozio": {"negozio", "store", "punto vendita", "shop", "filiale"},
    "store": {"negozio", "store", "punto vendita", "shop", "filiale"},
    "stato": {"stato", "status", "state"},
    "status": {"stato", "status", "state"},
}

_RE_YMD = re.compile(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s].*)?$")
_RE_DMY = re.compile(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{4})(?:\s.*)?$")
_RE_YM = re.compile(r"^(\d{4})[-/](\d{1,2})$")
_RE_MY = re.compile(r"^(\d{1,2})[-/](\d{4})$")
_RE_MONTH_WORD = re.compile(r"^([A-Za-zÀ-ÿ]+)\s+(\d{4})$")
_RE_DAY_MONTH_WORD = re.compile(r"^(\d{1,2})\s+([A-Za-zÀ-ÿ]+)\s+(\d{4})$")


def normalize_text_key(text: str) -> str:
    """Lowercase, strip accents, and collapse non-alphanumeric separators."""
    decomposed = unicodedata.normalize("NFKD", str(text))
    no_accents = "".join(ch for ch in decomposed if not unicodedata.combining(ch))
    cleaned = re.sub(r"[^a-zA-Z0-9]+", " ", no_accents).strip().lower()
    return cleaned


def is_undefined_token(val: Any) -> bool:
    if val is None:
        return True
    if isinstance(val, str):
        return val.strip().lower() in UNDEFINED_TOKENS
    return False


def parse_date_value(val: Any) -> dt.date | None:
    """Parse common Python/Excel/Italian/English date representations into a date."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, dt.datetime):
        return val.date()
    if isinstance(val, dt.date):
        return val
    if isinstance(val, (int, float)):
        return None

    text = str(val).strip()
    if not text or text.lower() in UNDEFINED_TOKENS:
        return None

    m = _RE_YMD.match(text)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            return dt.date(y, mo, d)
        except ValueError:
            return None

    m = _RE_DMY.match(text)
    if m:
        p1, p2, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        # Prefer European DD/MM/YYYY; fall back to MM/DD/YYYY if p2 > 12
        mo, d = (p2, p1) if p2 <= 12 else (p1, p2)
        try:
            return dt.date(y, mo, d)
        except ValueError:
            return None

    m = _RE_YM.match(text)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        try:
            return dt.date(y, mo, 1)
        except ValueError:
            return None

    m = _RE_MY.match(text)
    if m:
        mo, y = int(m.group(1)), int(m.group(2))
        try:
            return dt.date(y, mo, 1)
        except ValueError:
            return None

    norm = normalize_text_key(text)
    m = _RE_MONTH_WORD.match(norm)
    if m and m.group(1) in MONTH_MAP:
        return dt.date(int(m.group(2)), MONTH_MAP[m.group(1)], 1)

    m = _RE_DAY_MONTH_WORD.match(norm)
    if m and m.group(2) in MONTH_MAP:
        try:
            return dt.date(int(m.group(3)), MONTH_MAP[m.group(2)], int(m.group(1)))
        except ValueError:
            return None

    return None


def is_undefined_date(val: Any) -> bool:
    """Return True if value represents a missing or explicitly undefined date."""
    if is_undefined_token(val):
        return True
    return parse_date_value(val) is None


def matches_undefined_date(value: Any, rule: dict[str, Any]) -> bool:
    if value is None or (isinstance(value, str) and not value.strip()):
        return bool(rule.get("include_blanks", True))
    if "undefined_values" in rule:
        return isinstance(value, str) and value.strip().casefold() in {
            item.strip().casefold() for item in rule["undefined_values"]
        }
    return is_undefined_token(value)


def detect_header_row(rows: list[tuple[Any, ...]]) -> int:
    """Prefer the first row of labels that aligns with the table underneath it."""
    positions = [
        {i for i, value in enumerate(row) if value is not None and str(value).strip()}
        for row in rows[:40]
    ]
    candidates = []
    for index, fields in enumerate(positions[:30]):
        if not fields:
            continue
        labels = {
            normalize_text_key(value)
            for value in (rows[index][i] for i in fields)
            if isinstance(value, str) and parse_date_value(value) is None
        }
        if not labels:
            continue
        following = [
            fields_after for fields_after in positions[index + 1 : index + 7] if fields_after
        ]
        aligned = sum(len(fields & below) * 2 >= len(fields | below) for below in following)
        score = (len(fields) > 1, bool(aligned), len(labels) / len(fields), len(fields), -index)
        candidates.append((score, index + 1))
    return max(candidates)[1] if candidates else 1


def choose_source_sheets(
    profiles: list[WorkbookProfile], instruction: str
) -> tuple[list[WorkbookProfile], tuple[tuple[str, tuple[str, ...]], ...]]:
    """Bind named sheets or rank tables by request evidence, surfacing ties for review."""
    request = f" {normalize_text_key(instruction)} "
    matches = []
    ambiguities = []
    asks_dates = bool(re.search(r"\b(date?|dates|anno|year|mensile|monthly|month|mese)\b", request))
    asks_category = bool(re.search(r"\b(categori\w*|categor\w*|filter|filtra)\b", request))
    asks_numbers = bool(re.search(r"\b(calcol\w*|compute|calculate|multiply|sum|somma)\b", request))
    for profile in profiles:
        if profile.selected_sheet is not None:
            matches.append(profile)
            continue
        candidates = [s for s in profile.sheets if s.columns]
        scores = []
        for sheet in candidates:
            name = normalize_text_key(sheet.name)
            explicit = bool(name) and bool(
                re.search(rf"\b(?:sheet|foglio) {re.escape(name)} ", request)
            )
            header_hits = sum(f" {normalize_text_key(c.name)} " in request for c in sheet.columns)
            values = {normalize_text_key(v) for c in sheet.columns for v in c.distinct_values}
            values_hit = sum(len(v) >= 2 and f" {v} " in request for v in values)
            types = {c.inferred_type for c in sheet.columns}
            roles = sum(
                (
                    asks_dates and "date" in types,
                    asks_category and "category" in types,
                    asks_numbers and "number" in types,
                )
            )
            scores.append(((explicit, header_hits, values_hit, roles), sheet.name))
        if not scores:
            matches.append(profile)
            continue
        best = max(score for score, _ in scores)
        names = tuple(name for score, name in scores if score == best)
        if len(names) != 1:
            ambiguities.append((profile.path.name, names))
        matches.append(replace(profile, selected_sheet=names[0]))
    return matches, tuple(ambiguities)


def _dedupe_headers(raw_headers: list[Any]) -> tuple[str, ...]:
    used: set[str] = set()
    out: list[str] = []
    for idx, raw in enumerate(raw_headers, start=1):
        base = str(raw).strip() if raw is not None and str(raw).strip() else f"Col_{idx}"
        name, suffix = base, 1
        while name.casefold() in used:
            suffix += 1
            name = f"{base}_{suffix}"
        used.add(name.casefold())
        out.append(name)
    return tuple(out)


def _infer_column_profile(name: str, values: list[Any]) -> ColumnProfile:
    non_null = [v for v in values if not is_undefined_token(v)]
    undef_count = sum(1 for v in values if is_undefined_token(v))
    if not non_null:
        return ColumnProfile(
            name=name,
            inferred_type="text",
            non_null_count=0,
            undefined_count=len(values),
        )

    parsed_dates = [parse_date_value(v) for v in non_null]
    date_hits = sum(1 for d in parsed_dates if d is not None)
    num_hits = sum(1 for v in non_null if isinstance(v, (int, float)) and not isinstance(v, bool))

    # Also treat numeric strings as numbers if no date hit
    if date_hits == 0 and num_hits < len(non_null):
        for v in non_null:
            if isinstance(v, str):
                cleaned = v.strip().replace(",", ".")
                try:
                    float(cleaned)
                    num_hits += 1
                except ValueError:
                    pass

    total = len(non_null)
    years: set[int] = set()
    if date_hits >= max(1, int(total * 0.5)) or (
        date_hits >= 1 and any(k in normalize_text_key(name) for k in ("data", "date", "mese"))
    ):
        inferred = "date"
        years = {d.year for d in parsed_dates if d is not None}
        undef_dates = sum(1 for v in values if is_undefined_date(v))
        distinct = tuple(dict.fromkeys(str(v).strip() for v in non_null))[:50]
        return ColumnProfile(
            name=name,
            inferred_type=inferred,
            non_null_count=total,
            distinct_values=distinct,
            years=tuple(sorted(years)),
            undefined_count=undef_dates,
        )

    if num_hits == total:
        inferred = "number"
        distinct = tuple(dict.fromkeys(str(v).strip() for v in non_null))[:50]
        return ColumnProfile(
            name=name,
            inferred_type=inferred,
            non_null_count=total,
            distinct_values=distinct,
            undefined_count=undef_count,
        )

    distinct_strs = tuple(dict.fromkeys(str(v).strip() for v in non_null))
    inferred = "category" if len(distinct_strs) <= 50 else "text"
    return ColumnProfile(
        name=name,
        inferred_type=inferred,
        non_null_count=total,
        distinct_values=distinct_strs[:50],
        undefined_count=undef_count,
    )


def read_sheet_table(
    path: Path, sheet_name: str | None = None, header_row: int | None = None
) -> tuple[str, int, tuple[str, ...], list[dict[str, Any]]]:
    """Read a worksheet into (sheet_name, header_row, headers, list_of_row_dicts)."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        target = sheet_name
        if target is None:
            # Pick sheet with largest used rows
            best_name = wb.sheetnames[0]
            best_len = -1
            for sname in wb.sheetnames:
                ws_cand = wb[sname]
                row_cnt = sum(1 for r in ws_cand.iter_rows(values_only=True) if any(r))
                if row_cnt > best_len:
                    best_len = row_cnt
                    best_name = sname
            target = best_name

        ws = wb[target]
        all_rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()

    if not all_rows:
        return target, 1, (), []

    header_row = header_row or detect_header_row(all_rows)
    raw_header = list(all_rows[header_row - 1])
    # Trim trailing empty columns in header
    while raw_header and (raw_header[-1] is None or str(raw_header[-1]).strip() == ""):
        raw_header.pop()
    headers = _dedupe_headers(raw_header)
    col_count = len(headers)

    records: list[dict[str, Any]] = []
    for row in all_rows[header_row:]:
        trimmed = list(row[:col_count])
        while len(trimmed) < col_count:
            trimmed.append(None)
        if all(v is None or (isinstance(v, str) and v.strip() == "") for v in trimmed):
            continue
        records.append({headers[i]: trimmed[i] for i in range(col_count)})

    return target, header_row, headers, records


def profile_workbook(path: Path) -> WorkbookProfile:
    """Profile all worksheets in an Excel workbook in read-only mode."""
    wb_path = Path(path)
    sha = sha256_file(wb_path)
    wb = openpyxl.load_workbook(wb_path, data_only=True, read_only=True)
    sheet_profiles: list[SheetProfile] = []
    try:
        for sname in wb.sheetnames:
            ws = wb[sname]
            all_rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
            if not all_rows:
                sheet_profiles.append(SheetProfile(name=sname, header_row=1, row_count=0))
                continue
            header_row = detect_header_row(all_rows)
            raw_header = list(all_rows[header_row - 1])
            while raw_header and (raw_header[-1] is None or str(raw_header[-1]).strip() == ""):
                raw_header.pop()
            if not raw_header:
                sheet_profiles.append(SheetProfile(name=sname, header_row=header_row, row_count=0))
                continue
            headers = _dedupe_headers(raw_header)
            col_count = len(headers)
            data_rows: list[tuple[Any, ...]] = []
            for row in all_rows[header_row:]:
                trimmed = tuple(list(row[:col_count]) + [None] * max(0, col_count - len(row)))
                if all(v is None or (isinstance(v, str) and v.strip() == "") for v in trimmed):
                    continue
                data_rows.append(trimmed)

            col_profiles: list[ColumnProfile] = []
            for c_idx, h_name in enumerate(headers):
                col_vals = [r[c_idx] for r in data_rows]
                col_profiles.append(_infer_column_profile(h_name, col_vals))

            sheet_profiles.append(
                SheetProfile(
                    name=sname,
                    header_row=header_row,
                    row_count=len(data_rows),
                    columns=tuple(col_profiles),
                )
            )
    finally:
        wb.close()

    return WorkbookProfile(path=wb_path, sha256=sha, sheets=tuple(sheet_profiles))


def resolve_column_name(query: str, columns: tuple[str, ...]) -> tuple[str | None, tuple[str, ...]]:
    """Resolve a user column reference against workbook headers.

    Returns ``(matched_column, ambiguous_candidates)``.
    """
    if not query or not columns:
        return None, ()

    q_strip = query.strip()
    # 1. Exact case-insensitive
    exact = [c for c in columns if c.strip().lower() == q_strip.lower()]
    if len(exact) == 1:
        return exact[0], ()

    # 2. Accent & punctuation normalized exact match
    q_norm = normalize_text_key(q_strip)
    norm_matches = [c for c in columns if normalize_text_key(c) == q_norm]
    if len(norm_matches) == 1:
        return norm_matches[0], ()
    if len(norm_matches) > 1:
        return None, tuple(norm_matches)

    # 3. Bilingual synonym exact token match
    equiv_terms = _BILINGUAL_EQUIV.get(q_norm, set())
    if equiv_terms:
        syn_matches = [c for c in columns if normalize_text_key(c) in equiv_terms]
        if len(syn_matches) == 1:
            return syn_matches[0], ()
        if len(syn_matches) > 1:
            return None, tuple(syn_matches)

    # 4. Word/substring match
    q_tokens = set(q_norm.split())
    if q_tokens:
        partial = [
            c
            for c in columns
            if q_tokens.issubset(set(normalize_text_key(c).split()))
            or (len(q_norm) >= 4 and q_norm in normalize_text_key(c))
        ]
        if len(partial) == 1:
            return partial[0], ()
        if len(partial) > 1:
            return None, tuple(partial)

    return None, ()
