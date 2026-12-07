"""Bind unambiguous report clauses to actual worksheet columns before inference."""

from __future__ import annotations

import re
from collections.abc import Callable
from typing import Any

from excelguard.copilot.models import SheetProfile
from excelguard.copilot.profiler import MONTH_MAP, parse_date_value

_CLAUSES = re.compile(r"(?<=[.!?;])\s+|[\n;]+")
_FILTER = re.compile(
    r"\b(?:filter|keep|retain|include|exclude|select|consider|filtra|tieni|mantieni|"
    r"includi|escludi|scarta|seleziona|considera|conserva)\b",
    re.I,
)
_INCLUDE = re.compile(r"\b(?:keep|retain|include|consider|tieni|mantieni|includi|conserva)\b", re.I)
_YEAR = re.compile(
    r"\b(?:(?:calendar\s+year|year|anno(?:\s+solare)?)\s+|"
    r"(?:date|dates)\s+(?:of|in|during|del|nel|dell['’])\s*)(19\d{2}|2[01]\d{2}|2200)\b"
    r"|\b(19\d{2}|2[01]\d{2}|2200)\s+dates\b",
    re.I,
)
_NEGATIVE_YEAR = re.compile(
    r"\b(?:exclude|excluding|except|before|after|escludi|scarta|tranne|prima|dopo)\b",
    re.I,
)
_MONTHLY = re.compile(
    r"\b(?:monthly|by month|per month|mensile|per mese|mese per mese)\b",
    re.I,
)
_ALL_MONTHS = re.compile(
    r"\b(?:all (?:the )?(?:twelve |12 )?months|(?:twelve|12) months|tutti (?:i )?"
    r"(?:(?:dodici|12) )?mesi|(?:dodici|12) mesi|zero.count(?:s| months)?|mesi[^.]*zero)\b",
    re.I,
)
_BLANKS_OUT = re.compile(
    r"\b(?:exclude|ignore|escludi|scarta)\b[^.]{0,32}\b(?:blank|vuot[ei])\b", re.I
)
_BLANKS_IN = re.compile(
    r"\b(?:blank(?: dates)? or|include blank dates|includi (?:le )?date vuote)\b",
    re.I,
)
_ALT_DATE = re.compile(
    r"\b(?:or (?:rows (?:marked|with|where)|the literal)|"
    r"(?:e|o) (?:anche )?le righe (?:con|indicate come)|"
    r"undefined dates?|date non definit[ae]|unscheduled records)\b[^.]*",
    re.I,
)
_QUOTED = re.compile(r'"([^"\n]+)"|“([^”\n]+)”|«([^»\n]+)»|(?<!\w)\'([^\'\n]+)\'(?!\w)')
_GROUP = re.compile(r"\b(?:group|gruppo)\b", re.I)
_YEARS_IN_TEXT = re.compile(r"\b(?:19\d{2}|2[01]\d{2}|2200)\b")
_TOTAL_SCALE = re.compile(
    r"\b(?:multiply only\b[^.\n]{0,40}\bgrand total\b[^.\n]{0,28}\bby|"
    r"moltiplica (?:solo|soltanto)\b[^.\n]{0,40}\btotale generale\b[^.\n]{0,28}\bper)"
    r"\s+(-?\d+(?:[.,]\d+)?)",
    re.I,
)
_LIVE_TOTAL = re.compile(
    r"(?:\b(?:grand total|totale generale)\b[^.!?\n]{0,65}\b(?:excel formula|formula excel)\b|"
    r"\b(?:excel formula|formula excel)\b[^.!?\n]{0,65}\b(?:grand total|totale generale)\b)",
    re.I,
)


def mentions(text: str, value: str) -> bool:
    return bool(value and re.search(rf"(?<!\w){re.escape(value)}(?!\w)", text, re.I))


def _named_columns(clause: str, names: list[str]) -> list[str]:
    if not names:
        return []
    lookup = {name.casefold(): name for name in names}
    terms = "|".join(re.escape(name) for name in sorted(names, key=len, reverse=True))
    return list(
        dict.fromkeys(
            lookup[match.casefold()]
            for match in re.findall(rf"(?<!\w)(?:{terms})(?!\w)", clause, re.I)
            if match.casefold() in lookup
        )
    )


def _date_literals(clause: str, observed: tuple[str, ...]) -> list[str]:
    if not (alternative := _ALT_DATE.search(clause)):
        return []
    text = alternative[0]
    candidates = [
        next(value for value in match.groups() if value) for match in _QUOTED.finditer(text)
    ]
    candidates.extend(value for value in observed if mentions(text, value))
    return list(
        dict.fromkeys(
            value
            for value in candidates
            if len(value) > 1
            and not is_calendar_token(value)
            and value.casefold() not in {"blank", "vuoto", "vuote"}
        )
    )


def is_calendar_token(value: str) -> bool:
    text = value.strip().casefold()
    return (
        parse_date_value(text) is not None
        or text in MONTH_MAP
        or text == "yyyy-mm"
        or bool(re.fullmatch(r"\d{4}(?:[-/]\d{1,2}){0,2}", text))
    )


def explicit_constraints(
    instruction: str,
    sheet: SheetProfile,
    alias: Callable[[str, str], str],
) -> dict[str, Any]:
    """Return only requirements with an explicit clause and a unique binding."""
    columns = {column.name: column for column in sheet.columns}
    dates = [name for name, column in columns.items() if column.inferred_type == "date"]
    categories = [
        name for name, column in columns.items() if column.inferred_type in {"category", "text"}
    ]
    clauses = _CLAUSES.split(instruction)
    filters = []
    year_rules = []
    named_filter_columns = set()
    for clause in clauses:
        if not _FILTER.search(clause):
            continue
        named_filter_columns.update(_named_columns(clause, list(columns)))
        if (
            (year := _YEAR.search(clause))
            and not _NEGATIVE_YEAR.search(clause[: year.start()])
            and len(set(_YEARS_IN_TEXT.findall(clause))) == 1
        ):
            date_columns = _named_columns(clause, dates) or dates
            if len(date_columns) == 1:
                year_rules.append((date_columns[0], int(year[1] or year[2]), clause))
        names = _named_columns(clause, categories)
        if len(names) == 1 and re.search(r"\b(?:only|solo|soltanto)\b", clause, re.I):
            name = names[0]
            if _NEGATIVE_YEAR.search(clause):
                continue
            observed = columns[name].distinct_values
            values = [value for value in observed if len(value) > 1 and mentions(clause, value)]
            if values:
                filters.append(
                    {
                        "column": alias(name, "C"),
                        "kind": "category_include",
                        "values": [alias(value, "V") for value in values],
                    }
                )

    result: dict[str, Any] = {}
    # Multiple positive year clauses may express a union or refer to different date columns.
    if len({(name, year) for name, year, _ in year_rules}) == 1:
        name, year, clause = year_rules[0]
        date_alias = alias(name, "C")
        rule: dict[str, Any] = {
            "column": date_alias,
            "kind": "date_filter",
            "include_years": [year],
        }
        literals = _date_literals(clause, columns[name].distinct_values)
        for other in clauses:
            if (
                other != clause
                and _INCLUDE.search(other)
                and _named_columns(other, dates) == [name]
            ):
                literals.extend(_date_literals(other, columns[name].distinct_values))
        if literals:
            rule.update(
                include_undefined=True,
                undefined_values=list(dict.fromkeys(alias(value, "V") for value in literals)),
            )
        if _BLANKS_OUT.search(instruction) and not _BLANKS_IN.search(instruction):
            rule["include_blanks"] = False
        elif _BLANKS_IN.search(instruction) and not _BLANKS_OUT.search(instruction):
            rule.update(include_undefined=True, include_blanks=True)
        filters.append(rule)
        groups = [part for part in clauses if _MONTHLY.search(part)]
        group_dates = {candidate for part in groups for candidate in _named_columns(part, dates)}
        if groups and group_dates in (set(), {name}):
            group: dict[str, Any] = {"column": date_alias, "period": "month"}
            if _ALL_MONTHS.search(instruction):
                group["fill_years"] = [year]
            if len(set(literals)) == 1 and any(
                _GROUP.search(part) and mentions(part, literals[0]) for part in clauses
            ):
                group["undefined_label"] = alias(literals[0], "V")
            result["group"] = group
    if filters:
        result["filters"] = filters
        result["named_filter_columns"] = sorted(alias(name, "C") for name in named_filter_columns)
    if scale := _TOTAL_SCALE.search(instruction):
        result["grand_total_factor"] = float(scale[1].replace(",", "."))
    if live := _LIVE_TOTAL.search(instruction):
        before = instruction[max(0, live.start() - 15) : live.start()]
        if not re.search(r"\b(?:no|without|senza|nessuna)\b", before + live[0], re.I):
            result["grand_total_formula"] = True
    return result


def normalize_report(report: dict[str, Any], constraints: dict[str, Any]) -> dict[str, Any]:
    """Fill locked fields before compile and review, preserving other filters and outputs."""
    if not constraints:
        return report
    rules = [dict(rule) for rule in report.get("filters", [])]
    named = set(constraints.get("named_filter_columns", []))
    for required in constraints.get("filters", []):
        kind, column = required["kind"], required["column"]
        matched = next(
            (rule for rule in rules if rule["kind"] == kind and rule["column"] == column), {}
        )
        survivors = []
        for rule in rules:
            if (rule["kind"], rule["column"]) == (kind, column):
                if (
                    rule is not matched
                    and kind == "date_filter"
                    and any(rule.get(field) for field in ("exclude_years", "date_from", "date_to"))
                ):
                    survivors.append(rule)
                continue
            if (
                kind == "category_include"
                and rule["kind"].startswith("category_")
                and rule["column"] not in named
            ):
                keep = [
                    value for value in rule.get("values", []) if value not in required["values"]
                ]
                if keep:
                    survivors.append({**rule, "values": keep})
            elif (
                kind == "date_filter"
                and rule["kind"] == kind
                and rule["column"] not in named
                and (
                    not rule.get("include_years")
                    or rule["include_years"] == required["include_years"]
                )
                and not any(rule.get(field) for field in ("exclude_years", "date_from", "date_to"))
            ):
                continue
            else:
                survivors.append(rule)
        rules = [*survivors, {**matched, **required}]
    result = {**report, "filters": rules}
    if report.get("group"):
        group = {**report["group"], **constraints.get("group", {})}
        total = group.get("grand_total")
        if total and constraints.get("grand_total_formula"):
            group["formulas"] = True
        if (
            total
            and "grand_total_factor" in constraints
            and group.get("count_label")
            and not group.get("measures")
        ):
            group["grand_total"] = {
                **total,
                "scale": {
                    "column": group["count_label"],
                    "factor": constraints["grand_total_factor"],
                },
            }
        result["group"] = group
    return result
