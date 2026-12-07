"""Build the only workbook context allowed to cross the Groq boundary."""

from __future__ import annotations

import datetime as dt
import re
from collections.abc import Callable
from dataclasses import dataclass
from enum import StrEnum
from typing import Any

import openpyxl

from excelguard.copilot.models import ColumnProfile, SheetProfile, WorkbookProfile
from excelguard.copilot.profiler import MONTH_MAP, choose_source_sheets, parse_date_value
from excelguard.copilot.report_constraints import explicit_constraints, is_calendar_token


class Disclosure(StrEnum):
    SCHEMA = "Solo schema"
    SYNTHETIC = "Dati sintetici"
    SAMPLE = "Campione pseudonimizzato"


class PrivacyError(ValueError):
    """The request cannot be prepared or authorized for disclosure."""


class UnsafeProposal(PrivacyError):
    """A model response cannot cross the review boundary."""


# Only ordinary instruction vocabulary can pass verbatim. Source labels and values
# take precedence over this vocabulary wherever they occur in the request.
_WORDS = frozenset("""
a above active add after all also amount an and as ascending at authoritative average below
blank blanks by calculate calendar called category categories class column columns count
counts create data date dates day days december defined descending detail details divide do each
earliest eight eleven equal every excel exclude excluding export false fewer fewest fill filter
filtered find
first five followed for format formatted formatting formulas formula four from generate
grand greater group grouping has header headers how identify ignore in include including invalid
is it its items itself these such which whose
keep label labels last latest least leave less literal live log make many maximum mean measure
minimum month
monthly months more multiply name named no nonblank none not of omit on one only or order ordered
append
original other output over per plus preserve put records register report retain row rows seven that
marked even both empty
save scale score select set sheet sheets show six smallest sort sorted source state status
sum summary ten text than the their them then those three threshold time times to total
totals true twelve two unchanged undefined units until use using value values was where with
within workbook write year yearly years yyyy mm dd zero id
a ad al alla alle allo anche anno anni assegna autoritativo blank calcola calendario categoria
categorie che ciascun colonna colonne come compila con conserva conta conteggi conteggio copia
crea da dal dalla dalle dati data date definita definite definito definiti dei del della delle
dello dettagli dettaglio di dividi dodici dopo due e elenca è escludendo escludi etichetta
falso filtra
filtrati fogli foglio formatta formattata formattato formattazione formule formula genera
giorno giorni gruppo gruppi i il in includendo includi intervallo intestazione invalide la
lascia le lo mantieni media mese mesi mensile meno minimo massimo misura moltiplica nel nella
nome nominato non numero numeri o ogni oltre ordina ordine originali otto per poi presenti
prima quali quattro raggruppa registro resoconto ricava riepilogo righe riga riporta risultante
gli altri altre originale originali validi valida tutte entrambi entrambe
risultati salva senza sette sei mostra solo somma sorgente sotto stati stato su testo totale
totali tutte tutti tre ultimo ultima un una uno usa utilizza valide valore valori vero vuote
vuoto vuoti vuota zero tieni scarta generale chiamato solare
""".split()) | MONTH_MAP.keys()
_PRIVATE = re.compile(
    r"(?i)https?://|www\.|(?:\b[a-z]:[\\/]|\\\\|/(?:home|users|mnt|tmp|var)/)|"
    r"[\w.+%-]+@[\w.-]+\.[a-z]{2,}|\b(?:gsk_|sk-|ghp_|AKIA)[a-z0-9_-]+|"
    r"\b(?:bearer|password|api[ _-]?key|credential|credenzial[ei]|iban)\b|"
    r"\b(?:account|customer|employee|ticket|document|protocol|cliente|dipendente)\s+"
    r"(?:id\s+|n[.°]\s*)?\d+\b|\b(?:id|matricola)\s*[:=#]?\s*\d+\b|"
    r"\b(?:\d[ -]?){9,}\b|\[[^\]]+\.(?:xlsx?|xlsm)\]"
)
_PARTS = re.compile(
    r"\bEG_[A-Z]+\d+\b|\b[^\W\d]+[-_]?\d+\w*\b|"
    r"\b\d{4}-\d{2}-\d{2}\b|\b\d{1,2}/\d{1,2}/\d{4}\b|"
    r"\d+[.,]\d+|[^\W\d]+(?:_[\w]+)*|\d+",
    re.UNICODE,
)
_RESPONSE_ALIAS = re.compile(r"\bEG_[A-Z]+\d+\b", re.I)
_UNSUPPORTED_SIGNS = re.compile(r"[^\w\s.,;:!?()\[\]<>='\"+*/%&\-‘’“”–—«»]")
_TASK_CUE = re.compile(
    r"\b(?:report|sheet|sheets|filter|group|summary|records|column|columns|count|"
    r"foglio|fogli|filtra|riepilogo|righe|colonne|conta)\b", re.I
)
_CATEGORY_WORDS = {"active", "closed", "open", "retired", "attivo", "chiuso", "aperto"}
_OUTPUT_NAME = re.compile(
    r"\b(?:(?:create|make|add|crea|genera)\s+(?:(?:a|un|una)\s+)?"
    r"(?:(?:formatted|detail|summary|formattato|di dettaglio|di riepilogo)\s+)*"
    r"(?:sheet|foglio)\s+(?:di (?:dettaglio|riepilogo)\s+)?"
    r"(?:(?:named|called|chiamato|denominato)\s+)?|"
    r"(?:sheet|foglio)\s+(?:named|called|chiamato|denominato)\s+)"
    r"(?P<name>[^,.;:\n]+?)(?=\s+\b(?:with|using|for|con|per|contenente|che)\b|[,.;:\n]|$)",
    re.I,
)
_OUTPUT_COLUMNS = re.compile(
    r"\b(?:with|use|con|usa)\s+(?:(?:the|le)\s+)?(?:columns|colonne)\s+"
    r"(?P<names>[^.\n;]+?)(?=,\s*(?:(?:and )?labels|ordered|one row|ordinat\w*|una riga)\b"
    r"|[.\n;]|$)", re.I,
)
_NUMBER_CONTEXT = re.compile(
    r"(?:\b(?:year|years|anno|anni|by|per|factor|than|at least|at most|below|above|"
    r"under|over|meno di|più di|almeno|al massimo|sotto|oltre|between|tra)\s+|[<>=+*/]\s*|"
    r"\b(?:calendar|year|months?|mese|mesi|anno|dates?)\s+(?:of|del|in|nel)\s+)-?$",
    re.I,
)


@dataclass
class PrivateContext:
    outbound: dict[str, Any]
    local_values: dict[str, str]

    def missing_output_names(self, report: dict[str, Any]) -> list[str]:
        present = {report[part]["name"] for part in ("group", "detail") if report.get(part)}
        return [
            f"Use the required exact sheet name {name}."
            for name in self.outbound.get("required_output_names", []) if name not in present
        ]

    def calendar_findings(self, report: dict[str, Any]) -> list[str]:
        request = self.outbound["request"].casefold()
        group = report.get("group") or {}
        filters = [rule for rule in report.get("filters", []) if rule["kind"] == "date_filter"]
        findings = []
        if self.constraints_for(report).get("group") and not group:
            findings.append("Create the requested monthly summary sheet.")
        literal_sources = self.outbound.get("referenced_date_literals", {})
        date_literals = literal_sources.get(report.get("source"), {})
        if re.search(r"\b(?:keep|include|includi|mantieni)\b", request):
            for column, literals in date_literals.items():
                if not any(
                    rule["column"] == column and rule.get("include_undefined")
                    and set(literals) <= set(rule.get("undefined_values", [])) for rule in filters
                ):
                    values = ", ".join(literals)
                    findings.append(f"Keep explicit undefined dates {values} in {column}.")
        if re.search(r"\bblank(?: dates)? or\b", request) and not any(
            rule.get("include_blanks") and rule.get("include_undefined") for rule in filters
        ):
            findings.append("Include blank dates along with the explicit undefined date values.")
        years = {int(year) for year in re.findall(r"\b(?:19|20|21)\d{2}\b", request)}
        if len(years) == 1 and re.search(r"\b(?:zero.counts?|zero.months|mesi.*zero)\b", request):
            year = years.pop()
            if group.get("period") != "month" or group.get("fill_years") != [year]:
                findings.append(f"Generate all 12 months of {year}, including zero counts.")
            if not any(rule.get("include_years") == [year] for rule in filters):
                findings.append(f"Filter dated rows to the requested calendar year {year}.")
        if re.search(r"\b(?:exclude blank dates|escludi (?:le )?date vuote)\b", request):
            if not filters or any(rule.get("include_blanks") for rule in filters):
                findings.append("Exclude blank dates in the date filter.")
        if re.search(r"\buse (?:a )?live excel formula for the grand total\b", request):
            if not group.get("formulas") or not group.get("grand_total"):
                findings.append("Use a live Excel formula for the grand total.")
        scale = re.search(r"\bmultiply only\b[^.\n]*?\bby\s+(\d+(?:\.\d+)?)", request)
        if scale and "grand total" in request:
            total = group.get("grand_total") or {}
            if (total.get("scale") or {}).get("factor") != float(scale[1]):
                findings.append(f"Multiply only the grand total by {scale[1]}.")
        return findings

    def constraints_for(self, report: dict[str, Any]) -> dict[str, Any]:
        return self.outbound.get("explicit_constraints", {}).get(report.get("source"), {})

    def reject_calendar_literals(self, report: dict[str, Any]) -> None:
        for rule in report.get("filters", []):
            if rule["kind"] == "date_filter" and any(
                is_calendar_token(self.restore(value)) for value in rule.get("undefined_values", [])
            ):
                message = "I valori di data non definita contengono anni, mesi o date valide."
                raise UnsafeProposal(message)

    def missing_category_filters(self, report: dict[str, Any]) -> list[str]:
        # A uniquely bound category mentioned in a filtering request must survive
        # compilation, even if a separate model review misses the omission.
        request = self.outbound["request"]
        if not re.search(r"\b(filter|retain|keep|find|exclude|filtra|mantieni|escludi)\b",
                         request, re.I):
            return []
        sources = self.outbound.get("referenced_categories", {})
        columns = sources.get(report.get("source"), {})
        return [
            f"Category {value} is requested for column {column}; confirm its filter."
            for column, categories in columns.items()
            for value in categories
            if sum(value in options for options in columns.values()) == 1
            and not any(
                rule["column"] == column and rule["kind"].startswith("category_")
                and value in rule.get("values", []) for rule in report.get("filters", [])
            )
        ]

    def restore(self, value: Any) -> Any:
        if isinstance(value, dict):
            return {key: self.restore(item) for key, item in value.items()}
        if isinstance(value, list):
            return [self.restore(item) for item in value]
        if isinstance(value, str):
            return _RESPONSE_ALIAS.sub(lambda match: self._resolve(match[0]), value)
        return value

    def _resolve(self, alias: str) -> str:
        try:
            return self.local_values[alias.upper()]
        except KeyError:
            message = "Il modello ha restituito un segnaposto senza corrispondenza."
            raise UnsafeProposal(message) from None

    def review_report(self, report: dict[str, Any]) -> dict[str, Any]:
        # A provider can invent labels. The review may echo aliases and controlled
        # vocabulary only, even when a model generates unexpected free text.
        def verify(value: Any) -> None:
            if isinstance(value, dict):
                for key, item in value.items():
                    verify(key)
                    verify(item)
            elif isinstance(value, list):
                for item in value:
                    verify(item)
            elif isinstance(value, str) and (_PRIVATE.search(value) or any(
                token.casefold() not in _WORDS
                and token.casefold() not in _SCHEMA_WORDS
                and token.upper() not in self.local_values
                and not token[0].isdigit()
                for token in _PARTS.findall(value)
            )):
                raise UnsafeProposal("Il piano contiene testo esterno al vocabolario autorizzato.")

        verify(report)
        return report


_SCHEMA_WORDS = frozenset("""
source issues filters calculated detail group kind category_include category_exclude
numeric_compare date_filter operator include_years exclude_years date_from date_to
include_undefined include_blanks undefined_values expression descending formatted
formulas period label count_label fill_years undefined_label grand_total scale factor
measures alias func avg min max count_nonblank sort unscheduled overall date
""".split())


def build_private_context(
    instruction: str, workbook: WorkbookProfile, mode: Disclosure, *, authorize_sample: bool
) -> PrivateContext:
    if len(instruction) > 8000:
        raise PrivacyError("Le istruzioni superano il limite Groq di 8.000 caratteri.")
    if _PRIVATE.search(instruction) or _RESPONSE_ALIAS.search(instruction):
        raise PrivacyError(
            "Istruzioni bloccate: possibile credenziale, contatto, percorso, "
            "identificativo privato o segnaposto riservato. Usa una modalità locale."
        )
    if not _TASK_CUE.search(instruction):
        raise PrivacyError("Le istruzioni online richiedono un'operazione Excel riconoscibile.")
    if mode is Disclosure.SAMPLE and not authorize_sample:
        raise PrivacyError("Autorizza esplicitamente il campione pseudonimizzato.")

    selected, uncertain = choose_source_sheets([workbook], instruction)
    selected_sheet = selected[0].selected_sheet

    aliases: dict[str, str] = {}
    local: dict[str, str] = {}

    def alias(value: str, role: str) -> str:
        key = value.strip().casefold()
        if key not in aliases:
            token = f"EG_{role}{len(local) + 1}"
            local[token] = value
            aliases[key] = token
        return aliases[key]

    def pattern(value: str) -> str:
        return rf"(?<!\w){re.escape(value)}(?!\w)"

    sheets = [
        sheet for sheet in workbook.sheets
        if sheet.columns and workbook.selected_sheet in (None, sheet.name)
    ]
    if not sheets:
        raise PrivacyError("Nessun foglio dati disponibile per il contesto online.")
    first_clause = re.split(r"[.\n;]", instruction, maxsplit=1)[0]
    explicit = [sheet for sheet in sheets if re.search(pattern(sheet.name), first_clause, re.I)]
    if len(explicit) == 1 and re.search(r"\b(from|use|sheet|usa|dal|foglio)\b", first_clause, re.I):
        sheets = explicit
        selected_sheet, uncertain = sheets[0].name, ()
    output_names = [
        match["name"].strip(" '\"‘’“”«»") for match in _OUTPUT_NAME.finditer(instruction)
    ]
    output_names = [name for name in output_names if name and len(name) <= 31]
    for name in output_names:
        alias(name, "O")
    request_values: set[str] = set()
    allowed = {}
    mentioned = {}
    date_literals = {}
    exact = {}
    for sheet in sheets:
        sheet_id = alias(sheet.name, "S")
        request_values.add(sheet.name)
        allowed[sheet_id] = {}
        for column in sheet.columns:
            field_id = alias(column.name, "C")
            request_values.add(column.name)
            allowed[sheet_id][field_id] = column.inferred_type
            if column.inferred_type not in {"number", "date"}:
                matches = [
                    alias(value, "V") for value in column.distinct_values
                    if len(value) > 1
                    and (value.casefold() not in _WORDS or value.casefold() in _CATEGORY_WORDS)
                    and re.search(pattern(value), instruction, re.I)
                ]
                if matches:
                    mentioned.setdefault(sheet_id, {})[field_id] = sorted(set(matches))
                    request_values.update(local[token] for token in matches)
            elif column.inferred_type == "date":
                for value in column.distinct_values:
                    if len(value) > 1 and not is_calendar_token(value):
                        if re.search(pattern(value), instruction, re.I):
                            literal = alias(value, "V")
                            sheet_literals = date_literals.setdefault(sheet_id, {})
                            literals = sheet_literals.setdefault(field_id, [])
                            literals.append(literal)
                            request_values.add(value)

        if constraints := explicit_constraints(instruction, sheet, alias):
            exact[sheet_id] = constraints
            locked_categories = {
                rule["column"]: rule["values"] for rule in constraints.get("filters", [])
                if rule["kind"] == "category_include"
            }
            claimed = {value for values in locked_categories.values() for value in values}
            hints = mentioned.get(sheet_id, {})
            if claimed:
                mentioned[sheet_id] = {
                    column: [value for value in values if value not in claimed]
                    for column, values in hints.items()
                }
                mentioned[sheet_id].update(locked_categories)
            for rule in constraints.get("filters", []):
                if rule["kind"] == "date_filter":
                    literals = rule.get("undefined_values", [])
                    if literals:
                        date_literals[sheet_id] = {rule["column"]: literals}
                        request_values.update(local[token] for token in literals)

    output_columns = []
    for fields in _OUTPUT_COLUMNS.finditer(instruction):
        for field in re.split(r",|\s+(?:and|e)\s+", fields["names"], flags=re.I):
            name = re.sub(r"^(?:and|e)\s+", "", field.strip(), flags=re.I).strip(" '\"‘’“”")
            if not name or len(name) > 40 or len(name.split()) > 4:
                continue
            if name.casefold() not in _WORDS or name.casefold() in aliases:
                request_values.add(name)
                output_columns.append(alias(name, "H"))
            else:
                output_columns.append(name)

    if request_values or output_names:
        protected = {value.casefold() for value in request_values}
        output_words = {name.casefold(): name for name in output_names if name.casefold() in _WORDS}
        candidates = sorted(
            set(output_names) | request_values, key=lambda value: (-len(value), value.casefold())
        )
        names = re.compile("|".join(pattern(value) for value in candidates), re.I)

        def substitute(match: re.Match[str]) -> str:
            value = match[0]
            key = value.strip().casefold()
            quoted = match.start() and instruction[match.start() - 1] in "'\"‘“«"
            if (key in output_words and key not in protected
                    and value != output_words[key] and not quoted):
                return value
            return aliases[key]

        instruction = names.sub(substitute, instruction)

    def hide(match: re.Match[str]) -> str:
        word = match[0]
        if word in local or word.casefold() in _WORDS:
            return word
        if word[0].isdigit():
            before = instruction[max(0, match.start() - 24):match.start()]
            after = instruction[match.end():match.end() + 16]
            if parse_date_value(word) is not None or (
                re.fullmatch(r"\d{1,4}(?:[.,]\d{1,4})?", word)
                and (
                    _NUMBER_CONTEXT.search(before)
                    or re.match(r"\s+(?:dates?|years?|months?|mesi|anni|giorni)\b", after, re.I)
                )
            ):
                return word
        return alias(word, "T")

    sanitized = _PARTS.sub(hide, instruction)
    sanitized = re.sub(
        r"\blabels\s+(YYYY-MM)\s+and\s+", r"format month values as \1 and use the label ",
        sanitized, flags=re.I,
    )
    if _UNSUPPORTED_SIGNS.search(sanitized):
        raise PrivacyError("Le istruzioni contengono caratteri incompatibili con l'invio online.")

    outbound = {"request": sanitized, "authorized_sheets": allowed}
    if output_names:
        outbound["required_output_names"] = [aliases[name.casefold()] for name in output_names]
    if output_columns:
        outbound["requested_output_columns"] = output_columns
    if mentioned:
        outbound["referenced_categories"] = mentioned
    if date_literals:
        outbound["referenced_date_literals"] = date_literals
    if exact:
        outbound["explicit_constraints"] = exact
    if selected_sheet in request_values and not uncertain:
        outbound["likely_source"] = aliases[selected_sheet.casefold()]
    if mode is not Disclosure.SCHEMA:
        visible = [s for s in sheets if s.name == selected_sheet] if not uncertain else []
        if mode is Disclosure.SAMPLE and (not visible or not (workbook.selected_sheet or explicit)):
            raise PrivacyError("Seleziona un foglio sorgente prima di autorizzare il campione.")
        for sheet in visible or sheets[:3]:
            columns = sheet.columns[:6]
            sheet_id = aliases[sheet.name.casefold()]
            samples = outbound.setdefault("samples", {})
            if mode is Disclosure.SYNTHETIC:
                samples[sheet_id] = [
                    {
                        aliases[column.name.casefold()]: (
                            f"2060-01-0{row + 1}" if column.inferred_type == "date"
                            else 1000 + row if column.inferred_type == "number"
                            else f"synthetic_{aliases[column.name.casefold()]}_{row % 2 + 1}"
                        ) for column in columns
                    } for row in range(3)
                ]
            else:
                samples[sheet_id] = _pseudonymized_rows(workbook, sheet, columns, alias)
    return PrivateContext(outbound, local)


def _pseudonymized_rows(
    workbook: WorkbookProfile,
    sheet: SheetProfile,
    columns: tuple[ColumnProfile, ...],
    alias: Callable[[str, str], str],
) -> list[dict[str, Any]]:
    book = openpyxl.load_workbook(workbook.path, read_only=True, keep_links=False)
    try:
        rows = list(book[sheet.name].iter_rows(
            min_row=sheet.header_row + 1, max_row=sheet.header_row + 3, max_col=len(columns)
        ))
    finally:
        book.close()
    numbers = sorted({
        cell.value for row in rows for cell in row
        if cell.data_type == "n" and type(cell.value) in (int, float)
    })
    dates = sorted({
        date for row in rows for cell, column in zip(row, columns, strict=True)
        if column.inferred_type == "date" and cell.data_type not in {"f", "e"}
        and (date := parse_date_value(cell.value)) is not None
    })
    numeric = {value: 800_001 + rank for rank, value in enumerate(numbers)}
    parsed_dates = {
        value: (dt.date(2060, 1, 1) + dt.timedelta(days=rank)).isoformat()
        for rank, value in enumerate(dates)
    }
    samples = []
    for row in rows:
        data = {}
        for cell, column in zip(row, columns, strict=True):
            value = cell.value
            if value is None or cell.data_type in {"f", "e"}:
                masked = None
            elif (date := parse_date_value(value)) is not None and column.inferred_type == "date":
                masked = parsed_dates[date]
            elif isinstance(value, (int, float)) and not isinstance(value, bool):
                replacement = numeric[value]
                masked = replacement if isinstance(value, int) else float(replacement)
            elif isinstance(value, bool):
                continue  # Two possible values make a boolean pseudonym readily reversible.
            else:
                masked = alias(str(value), "V")
            data[alias(column.name, "C")] = masked
        samples.append(data)
    return samples
