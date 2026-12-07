"""Deterministic Italian/English natural-language instruction parser & plan validator."""

from __future__ import annotations

import ast
import re
import uuid
from dataclasses import replace
from typing import Any

from excelguard.copilot.models import (
    Ambiguity,
    AmbiguitySeverity,
    ColumnProfile,
    ExecutionPlan,
    OperationSpec,
    OperationType,
    SheetProfile,
    WorkbookProfile,
)
from excelguard.copilot.profiler import (
    MONTH_MAP,
    choose_source_sheets,
    normalize_text_key,
    parse_date_value,
    resolve_column_name,
)

_DANGEROUS_EXCEL_PREFIXES = (
    "WEBSERVICE(",
    "HYPERLINK(",
    "CMD|",
    "EXEC(",
    "SYSTEM(",
    "SHELL(",
    "CALL(",
    "REGISTER(",
    "IMPORTXML(",
    "IMPORTDATA(",
)

_UNSUPPORTED_PATTERNS: list[tuple[re.Pattern[str], str]] = [
    (
        re.compile(r"\b(?:invia|manda|send)\s+(?:una?\s+)?(?:e-?mail|mail|pec|messaggio)\b", re.I),
        "Invio email / SMTP non supportato (modalità 100% offline).",
    ),
    (
        re.compile(
            r"\b(?:chiama|interroga|scarica|fetch|call|connect)\b.*\b"
            r"(?:api|rest|http|https|web|internet|cloud|openai|chatgpt|claude)\b",
            re.I,
        ),
        "Chiamate di rete, web scraping o API cloud non supportate (modalità 100% offline).",
    ),
    (
        re.compile(
            r"\b(?:connetti|connect|query)\b.*\b"
            r"(?:sql|postgres|postgresql|mysql|oracle|odbc|database)\b",
            re.I,
        ),
        "Connessione a database SQL esterni non supportata.",
    ),
    (
        re.compile(
            r"\b(?:esegui|scrivi|genera|run|execute)\s+"
            r"(?:codice\s+python|python|script|vba|macro)\b",
            re.I,
        ),
        "Esecuzione di codice Python arbitrario o macro VBA non supportata per sicurezza.",
    ),
]

_IT_HINTS = {
    "filtra",
    "escludi",
    "includi",
    "raggruppa",
    "mensile",
    "annuale",
    "riepilogo",
    "quantita",
    "moltiplicatore",
    "calcola",
    "ordina",
    "foglio",
    "colonna",
    "colonne",
    "rimuovi",
    "duplicati",
    "unisci",
    "riconcilia",
    "date",
    "non",
    "definite",
    "periodo",
    "solo",
    "formattato",
    "grafico",
    "tabella",
}

_EN_HINTS = {
    "filter",
    "exclude",
    "include",
    "group",
    "monthly",
    "yearly",
    "summary",
    "quantity",
    "quantities",
    "multiplier",
    "multipliers",
    "calculate",
    "calculated",
    "sort",
    "sheet",
    "column",
    "columns",
    "remove",
    "duplicates",
    "merge",
    "reconcile",
    "undefined",
    "period",
    "only",
    "formatted",
    "chart",
    "pivot",
}


def detect_language(text: str) -> str:
    tokens = set(normalize_text_key(text).split())
    it_score = len(tokens & _IT_HINTS)
    en_score = len(tokens & _EN_HINTS)
    return "en" if en_score > it_score else "it"


def _detect_unsupported_requests(text: str) -> tuple[str, ...]:
    found: list[str] = []
    for pat, msg in _UNSUPPORTED_PATTERNS:
        if pat.search(text):
            found.append(msg)
    return tuple(dict.fromkeys(found))


def _check_safe_expression(expr: str, known_columns: set[str]) -> tuple[bool, str | None]:
    """Validate that an arithmetic expression contains only safe AST nodes and known columns."""
    cleaned = expr.strip()
    if cleaned.startswith("="):
        cleaned = cleaned[1:].strip()
    upper = cleaned.upper()
    for bad in _DANGEROUS_EXCEL_PREFIXES:
        if bad in upper:
            return False, f"Funzione Excel non consentita nell'espressione: {bad}"

    # Replace column names containing spaces with placeholder identifiers for AST check
    masked = cleaned
    for idx, col in enumerate(sorted(known_columns, key=len, reverse=True)):
        if col in masked:
            masked = re.sub(
                rf"(?<![A-Za-z0-9_]){re.escape(col)}(?![A-Za-z0-9_])",
                f"__col_{idx}__",
                masked,
            )

    try:
        tree = ast.parse(masked, mode="eval")
    except SyntaxError as exc:
        return False, f"Sintassi espressione non valida '{expr}': {exc.msg}"

    allowed_nodes = (
        ast.Expression,
        ast.BinOp,
        ast.UnaryOp,
        ast.Add,
        ast.Sub,
        ast.Mult,
        ast.Div,
        ast.UAdd,
        ast.USub,
        ast.Constant,
        ast.Name,
        ast.Load,
    )
    for node in ast.walk(tree):
        if not isinstance(node, allowed_nodes):
            return False, f"Costrutto non consentito nell'espressione: {type(node).__name__}"
        if isinstance(node, ast.Constant) and not isinstance(node.value, (int, float)):
            return False, f"Costante non numerica nell'espressione: {node.value!r}"
        if isinstance(node, ast.Name) and not node.id.startswith("__col_"):
            return False, f"Colonna o identificatore sconosciuto nell'espressione: '{node.id}'"

    return True, None


def _all_primary_columns(profiles: list[WorkbookProfile]) -> tuple[ColumnProfile, ...]:
    if not profiles or profiles[0].primary_sheet is None:
        return ()
    return profiles[0].primary_sheet.columns


def _find_columns_by_type(cols: tuple[ColumnProfile, ...], col_type: str) -> list[ColumnProfile]:
    return [c for c in cols if c.inferred_type == col_type]


def _pick_role_column(
    cols: tuple[ColumnProfile, ...],
    preferred_names: tuple[str, ...],
    col_type: str | None = None,
) -> tuple[str | None, tuple[str, ...]]:
    names = tuple(c.name for c in cols)
    for alias in preferred_names:
        matched, cands = resolve_column_name(alias, names)
        if matched:
            return matched, ()
        if cands:
            return None, cands
    if col_type:
        typed = [c.name for c in cols if c.inferred_type == col_type]
        if len(typed) == 1:
            return typed[0], ()
        if len(typed) > 1:
            return None, tuple(typed)
    return None, ()


def _split_clauses(text: str) -> list[str]:
    raw_lines = [ln.strip(" \t-•*") for ln in text.splitlines()]
    clauses: list[str] = []
    for ln in raw_lines:
        if not ln:
            continue
        ln = re.sub(r"^\d+[.)]\s*", "", ln).strip()
        for part in re.split(
            r";|(?<=[.!?])\s+(?=[A-Za-zÀ-ÿ])|,\s*(?=(?:escludi|escludendo|exclude|excluding|includi|include|calcola|calculate)\b)",
            ln,
            flags=re.I,
        ):
            p = part.strip()
            if p:
                clauses.append(p)
    return clauses


def _extract_category_filters(
    text: str,
    cols: tuple[ColumnProfile, ...],
) -> tuple[list[dict[str, Any]], list[Ambiguity]]:
    """Detect include/exclude category filters matching profiled distinct values."""
    filters: list[dict[str, Any]] = []
    ambiguities: list[Ambiguity] = []
    clauses = _split_clauses(text)

    cat_cols = [c for c in cols if c.inferred_type in ("category", "text") and c.distinct_values]
    if not cat_cols:
        return filters, ambiguities

    include_re = re.compile(
        r"\b(?:solo|includi|filtra(?:\s+per)?|tieni|mantieni|filter(?:\s+by)?|only|include|keep)\b",
        re.I,
    )
    exclude_re = re.compile(
        r"\b(?:escludi|senza|tranne|rimuovi|exclude|without|except|drop)\b",
        re.I,
    )

    for col in cat_cols:
        included_vals: list[str] = []
        excluded_vals: list[str] = []
        # Sort longest values first so "Nuova Apertura" matches before "Apertura"
        sorted_vals = sorted(col.distinct_values, key=len, reverse=True)

        for clause in clauses:
            # Split sub-parts if clause has both include and exclude verbs
            sub_parts = re.split(
                r"(?=\b(?:escludi|senza|tranne|exclude|without|except)\b)",
                clause,
                flags=re.I,
            )
            for part in sub_parts:
                part_norm = normalize_text_key(part)
                if not part_norm:
                    continue
                is_excl = bool(exclude_re.search(part))
                is_incl = bool(include_re.search(part)) and not is_excl

                # Also treat "apertura/opening" context clauses mentioning known categories
                if not is_excl and not is_incl:
                    continue

                used_positions: set[int] = set()
                for val in sorted_vals:
                    val_norm = normalize_text_key(val)
                    if not val_norm or len(val_norm) < 2:
                        continue
                    pat = re.compile(rf"(?<![a-z0-9]){re.escape(val_norm)}(?![a-z0-9])")
                    for match in pat.finditer(part_norm):
                        positions = set(range(*match.span()))
                        if positions & used_positions:
                            continue
                        used_positions.update(positions)
                        selected = excluded_vals if is_excl else included_vals
                        if val not in selected:
                            selected.append(val)

        if included_vals:
            filters.append(
                {
                    "kind": "category_include",
                    "column": col.name,
                    "values": included_vals,
                }
            )
        if excluded_vals:
            filters.append(
                {
                    "kind": "category_exclude",
                    "column": col.name,
                    "values": excluded_vals,
                }
            )

    return filters, ambiguities


def _extract_date_filters(
    text: str,
    date_col: ColumnProfile | None,
    lang: str,
) -> tuple[list[dict[str, Any]], bool, list[Ambiguity]]:
    """Parse year/month/range exclusions & inclusions and undefined-date handling."""
    filters: list[dict[str, Any]] = []
    ambiguities: list[Ambiguity] = []
    clauses = _split_clauses(text)
    norm_full = normalize_text_key(text)

    mentions_undef = bool(
        re.search(
            r"(?:date?\s+non\s+definit|da\s+definire|non\s+definit[ae]|indefinit|"
            r"undefined[- ]?dates?|undefined\s+group|tbd)",
            norm_full,
        )
    )
    excludes_undef = bool(
        re.search(
            r"(?:escludi|exclude|without|senza)\s+(?:le\s+|the\s+)?"
            r"(?:date?\s+non\s+definit|undefined[- ]?dates?|da\s+definire)",
            norm_full,
        )
    )
    token_clauses = [
        clause
        for clause in clauses
        if re.search(r"\b(?:undefined|non\s+definit\w*|indefinit\w*)\b", clause, re.I)
    ]
    custom_tokens = [
        match.group(1).strip()
        for clause in token_clauses
        for match in re.finditer(r"""["“«']([^"”»']+)["”»']""", clause)
    ]
    exclude_blanks = bool(
        re.search(
            r"\b(?:esclud\w*|exclude|excluding|without|senza|omit|skip)\b[^.;\n]{0,40}"
            r"\b(?:vuot[ei]|mancanti|blank|empty)\b",
            text,
            re.I,
        )
    )
    include_undefined = mentions_undef and not excludes_undef

    if date_col is None:
        return filters, include_undefined, ambiguities

    exclude_years: list[int] = []
    include_years: list[int] = []
    exclude_months: list[str] = []
    exclude_ranges: list[tuple[str, str]] = []
    date_from: str | None = None
    date_to: str | None = None

    for clause in clauses:
        c_norm = normalize_text_key(clause)
        is_excl_clause = bool(
            re.search(
                r"\b(?:escludi|escludendo|exclude|excluding|senza|without|tranne|except)\b",
                c_norm,
            )
        )

        # Explicit date ranges: "dal 2025-01-01 al 2025-03-31" / "from 2024-01-01 to 2024-06-30"
        m_range = re.search(
            r"(?:dal|da|from|between)\s+(\d{4}[-/]\d{1,2}(?:[-/]\d{1,2})?|\d{1,2}[-/]\d{1,2}[-/]\d{4})"
            r"\s+(?:al|a|to|and)\s+"
            r"(\d{4}[-/]\d{1,2}(?:[-/]\d{1,2})?|\d{1,2}[-/]\d{1,2}[-/]\d{4})",
            clause,
            re.I,
        )
        if m_range:
            d1 = parse_date_value(m_range.group(1))
            d2 = parse_date_value(m_range.group(2))
            if d1 and d2:
                if is_excl_clause:
                    exclude_ranges.append((d1.isoformat(), d2.isoformat()))
                else:
                    date_from = d1.isoformat()
                    date_to = d2.isoformat()
                continue

        # Quarter exclusion/inclusion: Q1 2024, Q2 2025
        for mq in re.finditer(r"\bQ([1-4])\s+(20\d{2}|19\d{2})\b", clause, re.I):
            q_num = int(mq.group(1))
            yr = int(mq.group(2))
            start_m = (q_num - 1) * 3 + 1
            months = [f"{yr:04d}-{m:02d}" for m in range(start_m, start_m + 3)]
            if is_excl_clause:
                for ym in months:
                    if ym not in exclude_months:
                        exclude_months.append(ym)

        # Month-year pairs like "gennaio 2024", "2024-03"
        for mm in re.finditer(r"\b([a-zA-ZÀ-ÿ]+)\s+(20\d{2}|19\d{2})\b", c_norm):
            m_word = mm.group(1)
            if m_word in MONTH_MAP:
                ym = f"{int(mm.group(2)):04d}-{MONTH_MAP[m_word]:02d}"
                if is_excl_clause and ym not in exclude_months:
                    exclude_months.append(ym)

        for mym in re.finditer(r"\b(20\d{2}|19\d{2})[-/](0?[1-9]|1[0-2])\b", clause):
            ym = f"{int(mym.group(1)):04d}-{int(mym.group(2)):02d}"
            if is_excl_clause and ym not in exclude_months:
                exclude_months.append(ym)

        # Year-level exclude/include (avoid double-counting years tied to a month/quarter)
        # Split on comma or "e"/"and" around exclude/include verbs
        sub_segments = re.split(
            r"(?=\b(?:escludi|exclude|solo|only|includi|include)\b)",
            c_norm,
        )
        for seg in sub_segments:
            seg_excl = bool(
                re.search(r"\b(?:escludi|escludendo|exclude|excluding|senza|without)\b", seg)
            )
            seg_incl = bool(
                re.search(
                    r"\b(?:solo|only|includi|include|anno|year|annata|mantieni|keep|retain)\b", seg
                )
            )
            if not (seg_excl or seg_incl):
                continue
            # Check if segment talks about period/year or bare 4-digit years
            for my in re.finditer(r"\b(19\d{2}|20\d{2})\b", seg):
                yr = int(my.group(1))
                # Skip if preceded by month name or Q1-Q4 in same segment
                prefix = seg[: my.start()].strip()
                last_tok = prefix.split()[-1] if prefix.split() else ""
                if last_tok in MONTH_MAP or re.match(r"^q[1-4]$", last_tok):
                    continue
                if seg_excl and yr not in exclude_years:
                    exclude_years.append(yr)
                elif seg_incl and not seg_excl and yr not in include_years:
                    include_years.append(yr)

    has_date_rule = bool(
        exclude_years or include_years or exclude_months or exclude_ranges or date_from or date_to
    )
    if has_date_rule or mentions_undef or exclude_blanks:
        filters.append(
            {
                "kind": "date_filter",
                "column": date_col.name,
                "include_years": include_years,
                "exclude_years": exclude_years,
                "exclude_months": exclude_months,
                "exclude_ranges": exclude_ranges,
                "date_from": date_from,
                "date_to": date_to,
                "include_undefined": include_undefined,
                **({"include_blanks": False} if exclude_blanks else {}),
                **({"undefined_values": custom_tokens} if custom_tokens else {}),
            }
        )
        if has_date_rule and date_col.undefined_count > 0 and not mentions_undef:
            msg = (
                f"La colonna '{date_col.name}' contiene {date_col.undefined_count} "
                "date non definite (es. vuote/TBD/Da definire). Le istruzioni non indicano "
                "esplicitamente se includerle: verranno escluse dal filtro temporale."
                if lang == "it"
                else f"Column '{date_col.name}' has {date_col.undefined_count} undefined dates; "
                "instructions did not specify whether to keep them (excluded by default)."
            )
            ambiguities.append(
                Ambiguity(
                    code="UNDEFINED_DATES_POLICY",
                    severity=AmbiguitySeverity.WARNING,
                    message=msg,
                    field=date_col.name,
                )
            )

    return filters, include_undefined, ambiguities


def _extract_numeric_filters(text: str, cols: tuple[ColumnProfile, ...]) -> list[dict[str, Any]]:
    filters: list[dict[str, Any]] = []
    num_cols = [c for c in cols if c.inferred_type == "number"]
    if not num_cols:
        return filters
    num_names = tuple(c.name for c in num_cols)

    # Pattern: <col> (>|>=|<|<=|==) <num>
    op_pat = re.compile(
        r"([A-Za-zÀ-ÿ0-9_ ]+?)\s*"
        r"(>=|<=|!=|==|>|<|maggiore\s+di|minore\s+di|greater\s+than|less\s+than)\s*"
        r"(-?\d+(?:[.,]\d+)?)",
        re.I,
    )
    op_map = {
        ">": ">",
        ">=": ">=",
        "<": "<",
        "<=": "<=",
        "==": "==",
        "!=": "!=",
        "maggiore di": ">",
        "greater than": ">",
        "minore di": "<",
        "less than": "<",
    }
    for m in op_pat.finditer(text):
        raw_col = m.group(1).strip()
        raw_op = re.sub(r"\s+", " ", m.group(2).strip().lower())
        val = float(m.group(3).replace(",", "."))
        # Take tail tokens if raw_col has preceding words
        tokens = raw_col.split()
        matched: str | None = None
        for start in range(len(tokens)):
            cand_q = " ".join(tokens[start:])
            col_hit, _ = resolve_column_name(cand_q, num_names)
            if col_hit:
                matched = col_hit
                break
        if matched and raw_op in op_map:
            filters.append(
                {
                    "kind": "numeric_compare",
                    "column": matched,
                    "operator": op_map[raw_op],
                    "value": val,
                }
            )
    return filters


def _extract_category_multipliers(
    text: str, category_cols: list[ColumnProfile]
) -> tuple[str | None, dict[str, float]]:
    """Parse per-category multipliers like 'moltiplicatori: Nuova Apertura = 3, Restyling = 2'."""
    m = re.search(
        r"(?:moltiplicator[ei]|multipliers?)\s*"
        r"(?:configurabil[ei]|per\s+categoria|by\s+category)?\s*:\s*([^\n;]+)",
        text,
        re.I,
    )
    if not m:
        return None, {}
    block = m.group(1)
    pairs = re.findall(r"([A-Za-zÀ-ÿ0-9 _-]+?)\s*=\s*(\d+(?:[.,]\d+)?)", block)
    if not pairs:
        return None, {}

    mapping: dict[str, float] = {}
    for k, v in pairs:
        mapping[k.strip()] = float(v.replace(",", "."))

    # Find matching category column
    for col in category_cols:
        norm_distinct = {normalize_text_key(d): d for d in col.distinct_values}
        matched_map: dict[str, float] = {}
        for k, val in mapping.items():
            kn = normalize_text_key(k)
            if kn in norm_distinct:
                matched_map[norm_distinct[kn]] = val
        if matched_map:
            return col.name, matched_map
    return (category_cols[0].name if category_cols else None), mapping


def _extract_calculations(
    text: str,
    cols: tuple[ColumnProfile, ...],
    lang: str,
) -> tuple[list[OperationSpec], list[str], list[Ambiguity]]:
    ops: list[OperationSpec] = []
    calculated_cols: list[str] = []
    ambiguities: list[Ambiguity] = []
    col_names = tuple(c.name for c in cols)
    known_set = set(col_names)

    # 1. Per-category multiplier overrides if explicitly given
    cat_cols = [c for c in cols if c.inferred_type in ("category", "text") and c.distinct_values]
    cat_col_for_mult, cat_mult_map = _extract_category_multipliers(text, cat_cols)
    mult_col, mult_amb = _pick_role_column(
        cols, ("Moltiplicatore", "Multiplier", "Coefficiente", "Factor")
    )

    if cat_mult_map and cat_col_for_mult:
        target_mult_col = mult_col or ("Moltiplicatore" if lang == "it" else "Multiplier")
        ops.append(
            OperationSpec(
                op=OperationType.CALCULATE_COLUMN,
                params={
                    "target_column": target_mult_col,
                    "formula_type": "category_multiplier_map",
                    "category_column": cat_col_for_mult,
                    "mapping": cat_mult_map,
                    "default_multiplier": 1.0,
                },
                description=f"Imposta '{target_mult_col}' per categoria da configurazione",
            )
        )
        known_set.add(target_mult_col)
        mult_col = target_mult_col

    # 2. Explicit formula assignments: "calcola <Target> = <Expr>"
    formula_pat = re.compile(
        r"(?:calcola(?:\s+la\s+colonna)?|calculate(?:\s+column)?|nuova\s+colonna|new\s+column)\s+"
        r"([A-Za-zÀ-ÿ0-9_ ]+?)\s*=\s*(.+?)(?=(?:\.\s|\.$|[;\n]|$))",
        re.I,
    )
    for m in formula_pat.finditer(text):
        target = m.group(1).strip().replace(" ", "_")
        expr = m.group(2).strip()
        ok, err = _check_safe_expression(expr, known_set)
        if not ok:
            ambiguities.append(
                Ambiguity(
                    code="UNSAFE_OR_INVALID_FORMULA",
                    severity=AmbiguitySeverity.BLOCKING,
                    message=err or f"Espressione non valida: {expr}",
                    field=target,
                )
            )
            continue
        ops.append(
            OperationSpec(
                op=OperationType.CALCULATE_COLUMN,
                params={
                    "target_column": target,
                    "formula_type": "expression",
                    "expression": expr,
                },
                description=f"Calcola colonna '{target}' = {expr}",
            )
        )
        calculated_cols.append(target)
        known_set.add(target)

    # 3. Calculated quantities using multiplier column or scalar multiplier
    wants_calc_qty = bool(
        re.search(
            r"(?:quantit[aà]\s+calcolat[ae]|calcol[ai]\s+(?:le\s+)?quantit[aà]|"
            r"calculated\s+quantit(?:y|ies)|compute\s+quantit(?:y|ies)|moltiplica\w*|multiply|multipliers?)",
            text,
            re.I,
        )
    )
    if wants_calc_qty and not calculated_cols:
        qty_col, qty_amb = _pick_role_column(
            cols, ("Quantita", "Quantità", "Quantity", "Qty", "Qta", "Unita", "Unità", "Units")
        )
        scalar_match = re.search(
            r"(?:moltiplicatore\s*(?:=|di|per|:)?|multiplier\s*(?:=|of|by|:)?|"
            r"moltiplica(?:\s+[\wÀ-ÿ]+){0,4}\s+per|multiply(?:\s+[\wÀ-ÿ]+){0,4}\s+by)"
            r"\s*(-?\d+(?:[.,]\d+)?)",
            text,
            re.I,
        )
        scalar_mult = float(scalar_match.group(1).replace(",", ".")) if scalar_match else None

        if mult_amb and not mult_col:
            ambiguities.append(
                Ambiguity(
                    code="AMBIGUOUS_MULTIPLIER_COLUMN",
                    severity=AmbiguitySeverity.BLOCKING,
                    message="Più colonne candidato per il moltiplicatore.",
                    candidates=mult_amb,
                )
            )
        elif qty_amb and not qty_col:
            ambiguities.append(
                Ambiguity(
                    code="AMBIGUOUS_QUANTITY_COLUMN",
                    severity=AmbiguitySeverity.BLOCKING,
                    message="Più colonne candidato per la quantità base.",
                    candidates=qty_amb,
                )
            )
        else:
            target_name = "Quantita_Calcolata" if lang == "it" else "Calculated_Quantity"
            if qty_col and mult_col and scalar_mult is None:
                expr = f"{qty_col} * {mult_col}"
                ops.append(
                    OperationSpec(
                        op=OperationType.CALCULATE_COLUMN,
                        params={
                            "target_column": target_name,
                            "formula_type": "expression",
                            "expression": expr,
                            "left_column": qty_col,
                            "right_column": mult_col,
                        },
                        description=f"Calcola '{target_name}' = {qty_col} * {mult_col}",
                    )
                )
                calculated_cols.append(target_name)
            elif qty_col and scalar_mult is not None:
                expr = f"{qty_col} * {scalar_mult}"
                ops.append(
                    OperationSpec(
                        op=OperationType.CALCULATE_COLUMN,
                        params={
                            "target_column": target_name,
                            "formula_type": "expression",
                            "expression": expr,
                            "left_column": qty_col,
                            "scalar": scalar_mult,
                        },
                        description=f"Calcola '{target_name}' = {qty_col} * {scalar_mult}",
                    )
                )
                calculated_cols.append(target_name)
            elif mult_col and not qty_col:
                ops.append(
                    OperationSpec(
                        op=OperationType.CALCULATE_COLUMN,
                        params={
                            "target_column": target_name,
                            "formula_type": "expression",
                            "expression": mult_col,
                            "left_column": mult_col,
                        },
                        description=f"Usa '{mult_col}' come '{target_name}' (1 * {mult_col})",
                    )
                )
                calculated_cols.append(target_name)
            else:
                num_cols = [c.name for c in _find_columns_by_type(cols, "number")]
                if len(num_cols) == 1 and scalar_mult is not None:
                    expr = f"{num_cols[0]} * {scalar_mult}"
                    ops.append(
                        OperationSpec(
                            op=OperationType.CALCULATE_COLUMN,
                            params={
                                "target_column": target_name,
                                "formula_type": "expression",
                                "expression": expr,
                                "left_column": num_cols[0],
                                "scalar": scalar_mult,
                            },
                            description=f"Calcola '{target_name}' = {expr}",
                        )
                    )
                    calculated_cols.append(target_name)
                else:
                    ambiguities.append(
                        Ambiguity(
                            code="MISSING_MULTIPLIER_OR_QTY",
                            severity=AmbiguitySeverity.BLOCKING,
                            message=(
                                "Richiesto calcolo quantità ma impossibile determinare "
                                "univocamente colonna quantità e moltiplicatore."
                            ),
                            candidates=tuple(num_cols),
                        )
                    )

    return ops, calculated_cols, ambiguities


def validate_plan(plan: ExecutionPlan, profiles: list[WorkbookProfile]) -> ExecutionPlan:
    """Bind the plan to the profiled tables and check all operation arguments."""
    from excelguard.copilot.plan_rules import check_operation_chain

    ambiguities = list(plan.ambiguities)
    ambiguities.extend(
        Ambiguity("INVALID_OPERATION", AmbiguitySeverity.BLOCKING, message)
        for message in check_operation_chain(plan, profiles)
    )
    return replace(
        plan,
        ambiguities=tuple(dict.fromkeys(ambiguities)),
        warnings=tuple(dict.fromkeys(plan.warnings)),
        source_tables=tuple(
            (profile.primary_sheet.name, profile.primary_sheet.header_row, profile.sha256)
            for profile in profiles
            if profile.primary_sheet is not None
        ),
    )


def parse_instructions(
    instruction_text: str,
    profiles: list[WorkbookProfile],
    *,
    mode_override: str | None = None,
    output_filename: str | None = None,
    check_coverage: bool = True,
) -> ExecutionPlan:
    """Deterministically interpret Italian/English instructions into a validated ExecutionPlan."""
    text = instruction_text.strip()
    lang = detect_language(text)
    plan_id = uuid.uuid4().hex[:12]
    source_paths = tuple(p.path for p in profiles)
    profiles, uncertain_sheets = choose_source_sheets(profiles, text)

    if mode_override in ("new_workbook", "transform_existing"):
        mode = mode_override
    elif re.search(
        r"\b(?:trasforma|aggiorna|modifica)\b.*\b(?:esistente|originale)\b|"
        r"\b(?:transform|update|modify)\b.*\bexisting\b",
        text,
        re.I,
    ):
        mode = "transform_existing"
    else:
        mode = "new_workbook"

    if output_filename:
        out_name = output_filename
    elif profiles:
        stem = profiles[0].path.stem
        out_name = f"{stem}_Copilot.xlsx"
    else:
        out_name = "Copilot_Output.xlsx"

    unsupported = _detect_unsupported_requests(text)
    ambiguities: list[Ambiguity] = []
    warnings: list[str] = []
    operations: list[OperationSpec] = []
    for workbook, names in uncertain_sheets:
        ambiguities.append(
            Ambiguity(
                "AMBIGUOUS_SOURCE_SHEET",
                AmbiguitySeverity.BLOCKING,
                f"Seleziona il foglio dati per {workbook}: {', '.join(names)}.",
                candidates=names,
            )
        )

    if not profiles or profiles[0].primary_sheet is None:
        ambiguities.append(
            Ambiguity(
                code="NO_WORKBOOK_DATA",
                severity=AmbiguitySeverity.BLOCKING,
                message="Nessun workbook Excel valido o nessun foglio dati rilevato.",
            )
        )
        return ExecutionPlan(
            plan_id=plan_id,
            mode=mode,
            source_workbooks=source_paths,
            output_filename=out_name,
            language=lang,
            operations=(),
            ambiguities=tuple(ambiguities),
            unsupported_requests=unsupported,
            interpretation_source="deterministic",
            raw_instruction=instruction_text,
        )

    if not text:
        ambiguities.append(
            Ambiguity(
                code="EMPTY_INSTRUCTIONS",
                severity=AmbiguitySeverity.BLOCKING,
                message="Inserisci istruzioni testuali o allega un documento di istruzioni.",
            )
        )
        return ExecutionPlan(
            plan_id=plan_id,
            mode=mode,
            source_workbooks=source_paths,
            output_filename=out_name,
            language=lang,
            operations=(),
            ambiguities=tuple(ambiguities),
            unsupported_requests=unsupported,
            interpretation_source="deterministic",
            raw_instruction=instruction_text,
        )

    primary_sheet: SheetProfile = profiles[0].primary_sheet
    cols = primary_sheet.columns
    col_names = primary_sheet.column_names

    # 1. Multi-workbook Merge / Join / Reconciliation
    if re.search(
        r"\b(?:unisci|accoda|combina|collega|incrocia|riconcilia|confronta|"
        r"merge|append|join|reconcile|compare)\b",
        text,
        re.I,
    ):
        if len(profiles) > 1:
            strategy = "append"
            if re.search(r"\b(?:riconcilia|confronta|reconcile|compare)\b", text, re.I):
                strategy = "reconcile"
            elif re.search(r"\b(?:left\s+join|collega\s+a\s+sinistra)\b", text, re.I):
                strategy = "left_join"
            elif re.search(r"\b(?:join|collega|incrocia)\b", text, re.I):
                strategy = "inner_join"

            key_col: str | None = None
            m_key = re.search(r"\b(?:su|per|chiave|on|by|key)\s+([A-Za-zÀ-ÿ0-9_]+)", text, re.I)
            if m_key:
                key_col, _ = resolve_column_name(m_key.group(1), col_names)
            if strategy in ("reconcile", "inner_join", "left_join") and not key_col:
                second_cols = (
                    profiles[1].primary_sheet.column_names if profiles[1].primary_sheet else ()
                )
                common = [c for c in col_names if c in second_cols]
                if len(common) == 1 and not m_key:
                    key_col = common[0]
                else:
                    ambiguities.append(
                        Ambiguity(
                            code="MISSING_JOIN_KEY",
                            severity=AmbiguitySeverity.BLOCKING,
                            message=(
                                "Join/riconciliazione richiesta ma nessuna colonna chiave "
                                "comune trovata."
                            ),
                        )
                    )
            operations.append(
                OperationSpec(
                    op=OperationType.MERGE_WORKBOOKS,
                    params={"strategy": strategy, "key_column": key_col},
                    description=f"Combina {len(profiles)} workbook (strategia: {strategy})",
                )
            )

    if len(profiles) > 1 and not operations:
        ambiguities.append(
            Ambiguity(
                "MULTIPLE_SOURCES",
                AmbiguitySeverity.BLOCKING,
                "Indica come combinare i workbook selezionati.",
            )
        )

    # 2. Data Cleaning & Deduplication
    if re.search(
        r"\b(?:pulisci|rimuovi\s+spazi|normalizza|trim|clean\s+data|clean\s+whitespace|"
        r"maiuscolo|minuscolo|uppercase|lowercase)\b",
        text,
        re.I,
    ):
        case_mode: str | None = None
        if re.search(r"\b(?:maiuscolo|uppercase)\b", text, re.I):
            case_mode = "upper"
        elif re.search(r"\b(?:minuscolo|lowercase)\b", text, re.I):
            case_mode = "lower"
        operations.append(
            OperationSpec(
                op=OperationType.CLEAN_DATA,
                params={
                    "trim_whitespace": True,
                    "drop_empty_rows": True,
                    "normalize_case": case_mode,
                },
                description="Pulizia dati (rimozione spazi superflui, righe vuote)",
            )
        )

    if re.search(
        r"\b(?:rimuovi\s+duplicati|elimina\s+duplicati|deduplica|remove\s+duplicates|deduplicate)\b",
        text,
        re.I,
    ):
        subset_cols: list[str] = []
        m_dup = re.search(
            r"(?:duplicati|duplicates)\s+(?:su|per|by|on)\s+([^\n;]+)",
            text,
            re.I,
        )
        if m_dup:
            for tok in re.split(r"[,&]|\be\b|\band\b", m_dup.group(1)):
                c_hit, _ = resolve_column_name(tok.strip(), col_names)
                if c_hit:
                    subset_cols.append(c_hit)
        operations.append(
            OperationSpec(
                op=OperationType.DEDUPLICATE,
                params={"columns": subset_cols, "keep": "first"},
                description="Rimozione righe duplicate",
            )
        )

    # 3. Column Selection
    m_sel = re.search(
        r"(?:seleziona(?:\s+solo)?(?:\s+le)?\s+colonne|mantieni(?:\s+solo)?(?:\s+le)?\s+colonne|"
        r"select(?:\s+only)?\s+columns?|keep(?:\s+only)?\s+columns?)\s*[:\s]+([^\n;.]+)",
        text,
        re.I,
    )
    if m_sel:
        selected: list[str] = []
        for tok in re.split(r"[,;]|\be\b|\band\b", m_sel.group(1)):
            cleaned_tok = tok.strip(" .")
            if not cleaned_tok:
                continue
            hit, cands = resolve_column_name(cleaned_tok, col_names)
            if hit:
                if hit not in selected:
                    selected.append(hit)
            elif cands:
                ambiguities.append(
                    Ambiguity(
                        code="AMBIGUOUS_COLUMN",
                        severity=AmbiguitySeverity.BLOCKING,
                        message=f"Colonna '{cleaned_tok}' ambigua.",
                        field=cleaned_tok,
                        candidates=cands,
                    )
                )
            else:
                ambiguities.append(
                    Ambiguity(
                        code="UNKNOWN_COLUMN",
                        severity=AmbiguitySeverity.BLOCKING,
                        message=f"Colonna '{cleaned_tok}' non trovata nel workbook.",
                        field=cleaned_tok,
                        candidates=col_names,
                    )
                )
        if selected:
            operations.append(
                OperationSpec(
                    op=OperationType.SELECT_COLUMNS,
                    params={"columns": selected},
                    description=f"Seleziona colonne: {', '.join(selected)}",
                )
            )

    # 4. Filtering (categories, dates/periods/undefined, numeric)
    cat_filters, cat_amb = _extract_category_filters(text, cols)
    ambiguities.extend(cat_amb)

    date_col_name, date_amb = _pick_role_column(
        cols,
        ("Data", "Date", "Data_Apertura", "Opening_Date", "Periodo", "Period"),
        col_type="date",
    )
    date_col_prof = next((c for c in cols if c.name == date_col_name), None)
    date_filters, include_undefined, date_ambs = _extract_date_filters(text, date_col_prof, lang)
    ambiguities.extend(date_ambs)

    num_filters = _extract_numeric_filters(text, cols)
    all_filter_rules = [*cat_filters, *date_filters, *num_filters]
    if all_filter_rules:
        operations.append(
            OperationSpec(
                op=OperationType.FILTER_ROWS,
                params={"rules": all_filter_rules},
                description=f"Filtra righe ({len(all_filter_rules)} criteri applicati)",
            )
        )

    # 5. Calculations & Multipliers
    calc_ops, calculated_cols, calc_amb = _extract_calculations(text, cols, lang)
    operations.extend(calc_ops)
    ambiguities.extend(calc_amb)

    # 6. Sorting
    m_sort = re.search(
        r"(?:ordina\s+per|sort\s+by)\s+([A-Za-zÀ-ÿ0-9_ ]+?)"
        r"(?:\s+(crescente|decrescente|asc|desc|ascending|descending))?(?:[.;,\n]|$)",
        text,
        re.I,
    )
    if m_sort:
        sort_q = m_sort.group(1).strip()
        sort_dir = (m_sort.group(2) or "asc").lower()
        descending = sort_dir in ("decrescente", "desc", "descending")
        sort_col, sort_amb = resolve_column_name(sort_q, col_names)
        if sort_col:
            operations.append(
                OperationSpec(
                    op=OperationType.SORT_ROWS,
                    params={"by": [{"column": sort_col, "descending": descending}]},
                    description=f"Ordina per '{sort_col}' ({'DESC' if descending else 'ASC'})",
                )
            )
        elif sort_amb:
            ambiguities.append(
                Ambiguity(
                    code="AMBIGUOUS_SORT_COLUMN",
                    severity=AmbiguitySeverity.BLOCKING,
                    message=f"Colonna di ordinamento '{sort_q}' ambigua.",
                    candidates=sort_amb,
                )
            )

    # 7. Grouping, Counting, Monthly/Yearly Summaries
    wants_monthly = bool(
        re.search(
            r"\b(?:riepilogo\s+mensile|raggruppa\s+per\s+mese|raggruppamento\s+mensile|per\s+mese|"
            r"mesi\s+con\s+zero|tutti\s+i\s+12\s+mesi|"
            r"monthly\s+summary|monthly\s+grouping|group\s+by\s+month|by\s+month|all\s+12\s+months)\b",
            text,
            re.I,
        )
    )
    wants_yearly = bool(
        re.search(
            r"\b(?:riepilogo\s+annuale|raggruppa\s+per\s+anno|per\s+anno|"
            r"yearly\s+summary|yearly\s+grouping|group\s+by\s+year|by\s+year)\b",
            text,
            re.I,
        )
    )
    m_group_col = re.search(
        r"\b(?:raggruppa\s+per|group\s+by)\s+([A-Za-zÀ-ÿ0-9_ ]+?)"
        r"(?=[.;,\n]|$|\s+(?:e|and)\s+(?:somma|sum|average|media|count|conta)\b)",
        text,
        re.I,
    )

    has_summary = False
    summary_sheet_name = "Riepilogo" if lang == "it" else "Summary"
    if wants_monthly or wants_yearly or m_group_col:
        if (wants_monthly or wants_yearly) and not date_col_name:
            if date_amb:
                ambiguities.append(
                    Ambiguity(
                        code="AMBIGUOUS_DATE_COLUMN",
                        severity=AmbiguitySeverity.BLOCKING,
                        message=(
                            "Più colonne data trovate; specifica la colonna data per il riepilogo."
                        ),
                        candidates=date_amb,
                    )
                )
            else:
                ambiguities.append(
                    Ambiguity(
                        code="MISSING_DATE_COLUMN",
                        severity=AmbiguitySeverity.BLOCKING,
                        message="Riepilogo temporale richiesto ma nessuna colonna data trovata.",
                    )
                )
        else:
            aggs: list[dict[str, Any]] = []
            explicit_agg = re.compile(
                r"\b(sum|somma|average|media|maximum|max|minimo|minimum|min|massimo|"
                r"count|conta)\s+(?:(?:di|of|la|the)\s+)?[\"']?([\wÀ-ÿ]+(?: [\wÀ-ÿ]+)*?)[\"']?"
                r"(?=\s+\b(?:per|by|in|e|and)\b|[,.!;\n]|$)",
                re.I,
            )
            agg_functions = {
                "somma": "sum",
                "sum": "sum",
                "average": "avg",
                "media": "avg",
                "maximum": "max",
                "massimo": "max",
                "max": "max",
                "minimo": "min",
                "minimum": "min",
                "min": "min",
                "count": "count_nonblank",
                "conta": "count_nonblank",
            }
            for match in explicit_agg.finditer(text):
                name, _ = resolve_column_name(match[2], (*col_names, *calculated_cols))
                if name:
                    func = agg_functions[match[1].lower()]
                    aggs.append({"column": name, "func": func, "alias": f"{func}_{name}"})
            # Base numeric column(s)
            qty_col, _ = _pick_role_column(
                cols, ("Quantita", "Quantità", "Quantity", "Qty", "Qta", "Unita", "Unità", "Units")
            )
            amt_col, _ = _pick_role_column(
                cols, ("Importo", "Amount", "Valore", "Value", "Totale", "Total")
            )

            for c_name in calculated_cols:
                if not any(item["column"] == c_name and item["func"] == "sum" for item in aggs):
                    aggs.append({"column": c_name, "func": "sum", "alias": c_name})

            if qty_col and not any(item["column"] == qty_col for item in aggs):
                alias = "Quantita_Base" if lang == "it" else "Base_Quantity"
                aggs.append({"column": qty_col, "func": "sum", "alias": alias})

            if amt_col and not any(item["column"] == amt_col for item in aggs):
                alias = "Totale_Importo" if lang == "it" else "Total_Amount"
                aggs.append({"column": amt_col, "func": "sum", "alias": alias})

            if (
                not any(item["func"] == "avg" for item in aggs)
                and re.search(r"\b(?:media|average|avg)\b", text, re.I)
                and (qty_col or amt_col)
            ):
                target_avg = amt_col or qty_col
                aggs.append({"column": target_avg, "func": "avg", "alias": f"Media_{target_avg}"})

            if wants_monthly:
                granularity = "month"
                group_cols = [date_col_name]
                group_label = "Mese" if lang == "it" else "Month"
                summary_sheet_name = "Riepilogo_Mensile" if lang == "it" else "Monthly_Summary"
            elif wants_yearly:
                granularity = "year"
                group_cols = [date_col_name]
                group_label = "Anno" if lang == "it" else "Year"
                summary_sheet_name = "Riepilogo_Annuale" if lang == "it" else "Yearly_Summary"
            else:
                granularity = "column"
                raw_gcol = m_group_col.group(1).strip() if m_group_col else ""
                resolved_gcol, g_amb = resolve_column_name(raw_gcol, col_names)
                if not resolved_gcol:
                    ambiguities.append(
                        Ambiguity(
                            code="UNKNOWN_GROUP_COLUMN",
                            severity=AmbiguitySeverity.BLOCKING,
                            message=(
                                f"Colonna di raggruppamento '{raw_gcol}' non trovata o ambigua."
                            ),
                            candidates=g_amb or col_names,
                        )
                    )
                    resolved_gcol = raw_gcol
                group_cols = [resolved_gcol]
                group_label = resolved_gcol
                summary_sheet_name = "Riepilogo" if lang == "it" else "Summary"

            date_rule = next((r for r in date_filters if r["kind"] == "date_filter"), {})
            fill_months = wants_monthly and bool(
                re.search(
                    r"\b(?:12\s+mes[ei]|12\s+months|zero.count|mesi\s+(?:vuoti|a\s+zero))\b",
                    text,
                    re.I,
                )
            )
            fill_years = date_rule.get("include_years", []) if fill_months else []
            if fill_months and len(fill_years) != 1:
                ambiguities.append(
                    Ambiguity(
                        "MISSING_MONTH_YEAR",
                        AmbiguitySeverity.BLOCKING,
                        "Specifica un solo anno civile per mostrare tutti i 12 mesi.",
                    )
                )
            undef_label = (
                ("Date non definite" if lang == "it" else "Undefined Dates")
                if include_undefined
                else None
            )
            count_label = "Conteggio" if lang == "it" else "Record_Count"
            operations.append(
                OperationSpec(
                    op=OperationType.GROUP_AGGREGATE,
                    params={
                        "granularity": granularity,
                        "group_by": group_cols,
                        "group_column_label": group_label,
                        "count_label": count_label,
                        "include_count": True,
                        "undefined_group_label": undef_label,
                        "aggregations": aggs,
                        **({"fill_years": fill_years} if fill_years else {}),
                        **(
                            {"undefined_values": date_rule["undefined_values"]}
                            if "undefined_values" in date_rule
                            else {}
                        ),
                        **(
                            {"include_blanks": False}
                            if date_rule.get("include_blanks") is False
                            else {}
                        ),
                    },
                    description=f"Raggruppamento ({granularity}) su {', '.join(group_cols)}",
                    target_dataset="main",
                    output_dataset="summary",
                )
            )
            has_summary = True

    # 8. Output Sheet Creation & Formatting
    formatted = (
        bool(
            re.search(
                r"\b(?:formattat[oa]|tabella\s+formattata|riepilogo\s+excel|formatted|excel\s+summary|format)\b",
                text,
                re.I,
            )
        )
        or has_summary
    )

    wants_pivot = bool(
        re.search(r"\b(?:tabella\s+pivot|pivot\s+table|crea\s+pivot|create\s+pivot)\b", text, re.I)
    )

    wants_filtered_sheet = (
        bool(
            re.search(
                r"\b(?:record\s+filtrat[ieo]|dati\s+filtrat[ieo]|righe\s+filtrat[ieo]|"
                r"dettagli[oi]|filtered\s+records|filtered\s+rows|details)\b",
                text,
                re.I,
            )
        )
        or wants_pivot
        or not has_summary
    )

    detail_sheet = "Record_Filtrati" if lang == "it" else "Filtered_Records"
    if wants_filtered_sheet and (operations or mode == "new_workbook"):
        operations.append(
            OperationSpec(
                op=OperationType.CREATE_SHEET,
                params={
                    "sheet_name": detail_sheet,
                    "dataset": "main",
                    "formatted": True,
                    "totals_row": False,
                    "highlight_undefined": False,
                },
                description=f"Crea foglio '{detail_sheet}'",
                target_dataset="main",
            )
        )

    if has_summary:
        operations.append(
            OperationSpec(
                op=OperationType.CREATE_SHEET,
                params={
                    "sheet_name": summary_sheet_name,
                    "dataset": "summary",
                    "formatted": formatted,
                    "totals_row": True,
                    "highlight_undefined": include_undefined,
                },
                description=f"Crea foglio riepilogo formattato '{summary_sheet_name}'",
                target_dataset="summary",
            )
        )

    # 9. Charts & PivotTables
    if re.search(r"\b(?:grafico|chart)\b", text, re.I):
        chart_type = "bar"
        if re.search(r"\b(?:linee|linea|line)\b", text, re.I):
            chart_type = "line"
        elif re.search(r"\b(?:torta|pie)\b", text, re.I):
            chart_type = "pie"
        target_chart_sheet = (
            summary_sheet_name
            if has_summary
            else ("Record_Filtrati" if lang == "it" else "Filtered_Records")
        )
        operations.append(
            OperationSpec(
                op=OperationType.ADD_CHART,
                params={
                    "sheet_name": target_chart_sheet,
                    "chart_type": chart_type,
                    "title": f"Grafico {target_chart_sheet}",
                },
                description=f"Aggiungi grafico ({chart_type}) in '{target_chart_sheet}'",
            )
        )

    if wants_pivot:
        source_sheet = "Record_Filtrati" if lang == "it" else "Filtered_Records"
        pivot_sheet = "Pivot_Copilot"
        cat_col_pivot, _ = _pick_role_column(
            cols,
            ("Categoria", "Category", "Tipo", "Type", "Regione", "Region"),
            col_type="category",
        )
        val_col_pivot = (
            calculated_cols[0]
            if calculated_cols
            else _pick_role_column(
                cols, ("Quantita", "Quantity", "Importo", "Amount"), col_type="number"
            )[0]
        )
        operations.append(
            OperationSpec(
                op=OperationType.ADD_PIVOT,
                params={
                    "source_sheet": source_sheet,
                    "target_sheet": pivot_sheet,
                    "pivot_name": "CopilotPivot",
                    "row_field": cat_col_pivot or col_names[0],
                    "value_field": val_col_pivot or col_names[-1],
                },
                description=f"Crea PivotTable nativa '{pivot_sheet}' (richiede Excel COM)",
            )
        )

    if check_coverage and not unsupported:
        from excelguard.copilot.requirements import check_instruction_coverage

        ambiguities.extend(check_instruction_coverage(text, operations))

    if not operations and not unsupported:
        ambiguities.append(
            Ambiguity(
                code="NO_OPERATIONS_PARSED",
                severity=AmbiguitySeverity.BLOCKING,
                message=(
                    "Impossibile tradurre le istruzioni in operazioni deterministiche. "
                    "Specifica colonne, filtri, calcoli o raggruppamenti in modo esplicito."
                    if lang == "it"
                    else "Could not interpret instructions into deterministic operations. "
                    "Please specify explicit filters, calculations, or groupings."
                ),
            )
        )

    raw_plan = ExecutionPlan(
        plan_id=plan_id,
        mode=mode,
        source_workbooks=source_paths,
        output_filename=out_name,
        language=lang,
        operations=tuple(operations),
        ambiguities=tuple(ambiguities),
        unsupported_requests=unsupported,
        interpretation_source="deterministic",
        raw_instruction=instruction_text,
        warnings=tuple(warnings),
    )
    return validate_plan(raw_plan, profiles)
