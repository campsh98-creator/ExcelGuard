"""Core data models and enums for ExcelGuard."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import StrEnum
from pathlib import Path
from typing import Any


class Severity(StrEnum):
    INFO = "INFO"
    WARNING = "WARNING"
    ERROR = "ERROR"


class WorkbookStatus(StrEnum):
    VALIDATO = "VALIDATO"
    GIA_CORRETTO = "GIA_CORRETTO"
    REVISIONE_MANUALE = "REVISIONE_MANUALE"
    DA_VERIFICARE = "DA_VERIFICARE"
    ERRORE = "ERRORE"


class FindingKind(StrEnum):
    CORRUPTED_FILE = "CORRUPTED_FILE"
    UNSUPPORTED_FORMAT = "UNSUPPORTED_FORMAT"
    ENCRYPTED_FILE = "ENCRYPTED_FILE"
    FORMULA_ERROR = "FORMULA_ERROR"
    BROKEN_REFERENCE = "BROKEN_REFERENCE"
    MISSING_FORMULA = "MISSING_FORMULA"
    FORMULA_INCONSISTENCY = "FORMULA_INCONSISTENCY"
    DATA_VALIDATION = "DATA_VALIDATION"
    PIVOT_ISSUE = "PIVOT_ISSUE"
    EXTERNAL_LINK = "EXTERNAL_LINK"


class FixAction(StrEnum):
    RESTORE_MISSING_FORMULA = "RESTORE_MISSING_FORMULA"
    REPAIR_BROKEN_FORMULA = "REPAIR_BROKEN_FORMULA"
    RECALCULATE_WORKBOOK = "RECALCULATE_WORKBOOK"
    TRIM_WHITESPACE = "TRIM_WHITESPACE"
    NORMALIZE_CASE = "NORMALIZE_CASE"
    UPDATE_PIVOT_FILTER = "UPDATE_PIVOT_FILTER"
    EXPAND_PIVOT_SOURCE = "EXPAND_PIVOT_SOURCE"
    REFRESH_PIVOT = "REFRESH_PIVOT"


@dataclass(frozen=True)
class CellSnapshot:
    coordinate: str
    value: Any
    formula: str | None = None
    cell_type: str | None = None
    is_error: bool = False


@dataclass(frozen=True)
class PivotPageField:
    name: str
    selected_item: str | None = None
    multiple_items: bool = False
    items: tuple[str, ...] = ()
    hidden_items: tuple[str, ...] = ()


@dataclass(frozen=True)
class PivotDataField:
    name: str
    subtotal: str = "sum"


@dataclass(frozen=True)
class PivotInspection:
    name: str
    target_sheet: str
    location_ref: str
    source_sheet: str
    source_ref: str
    page_fields: tuple[PivotPageField, ...] = ()
    row_fields: tuple[str, ...] = ()
    col_fields: tuple[str, ...] = ()
    data_fields: tuple[PivotDataField, ...] = ()
    part_path: str = ""
    cache_part_path: str = ""


@dataclass(frozen=True)
class WorkbookInspection:
    path: Path
    sha256: str
    is_valid_zip: bool
    is_encrypted: bool
    format_supported: bool
    sheets: tuple[str, ...] = ()
    defined_names: dict[str, str] = field(default_factory=dict)
    external_links: tuple[str, ...] = ()
    chart_parts: tuple[str, ...] = ()
    drawing_parts: tuple[str, ...] = ()
    table_parts: tuple[str, ...] = ()
    has_vba_macros: bool = False
    pivots: tuple[PivotInspection, ...] = ()
    cells: dict[str, dict[str, CellSnapshot]] = field(default_factory=dict)
    error_message: str | None = None

    @property
    def has_complex_features(self) -> bool:
        return bool(self.pivots or self.chart_parts or self.drawing_parts or self.has_vba_macros)

    @property
    def is_simple_xlsx(self) -> bool:
        return self.is_valid_zip and not self.is_encrypted and not self.has_complex_features


@dataclass(frozen=True)
class Finding:
    kind: FindingKind
    severity: Severity
    sheet: str
    location: str
    message: str
    auto_fixable: bool = False
    proposed_action: FixAction | None = None
    expected_value: str | None = None
    current_value: str | None = None
    metadata: dict[str, Any] = field(default_factory=dict)


@dataclass(frozen=True)
class PlannedFix:
    action: FixAction
    sheet: str
    location: str
    description: str
    before: str | None
    after: str
    metadata: dict[str, Any] = field(default_factory=dict)


@dataclass(frozen=True)
class AppliedFix:
    action: FixAction
    sheet: str
    location: str
    before: str | None
    after: str
    succeeded: bool
    detail: str = ""


@dataclass(frozen=True)
class ChangeRecord:
    sheet: str
    location: str
    action: str
    before: str | None
    after: str | None
    validated: bool


@dataclass(frozen=True)
class ValidationCheck:
    name: str
    passed: bool
    detail: str


@dataclass(frozen=True)
class ValidationResult:
    status: WorkbookStatus
    checks: tuple[ValidationCheck, ...]
    original_sha256_verified: bool
    output_sha256: str | None
    summary: str

    @property
    def all_checks_passed(self) -> bool:
        return all(c.passed for c in self.checks)


@dataclass(frozen=True)
class AnalysisResult:
    path: Path
    inspection: WorkbookInspection
    findings: tuple[Finding, ...]
    elapsed_seconds: float


@dataclass(frozen=True)
class CorrectionPlan:
    source_path: Path
    original_sha256: str
    planned_fixes: tuple[PlannedFix, ...]
    manual_review_findings: tuple[Finding, ...]
    requires_com: bool
    no_changes_needed: bool
    blocked_reason: str | None = None


@dataclass(frozen=True)
class WorkbookReport:
    source_path: Path
    output_path: Path | None
    original_sha256: str
    output_sha256: str | None
    status: WorkbookStatus
    findings: tuple[Finding, ...]
    planned_fixes: tuple[PlannedFix, ...]
    applied_fixes: tuple[AppliedFix, ...]
    changes: tuple[ChangeRecord, ...]
    validation: ValidationResult
    elapsed_seconds: float
    used_com: bool
    error_detail: str | None = None


@dataclass(frozen=True)
class BatchSummary:
    started_at: str
    finished_at: str
    elapsed_seconds: float
    output_dir: Path
    reports: tuple[WorkbookReport, ...]
    cancelled: bool = False

    def count_by_status(self, status: WorkbookStatus) -> int:
        return sum(1 for r in self.reports if r.status == status)


@dataclass(frozen=True)
class FormulaColumnRule:
    sheet: str
    column: str
    start_row: int
    template: str
    end_row: int | None = None


@dataclass(frozen=True)
class DataValidationRule:
    sheet: str
    column: str
    start_row: int = 2
    required: bool = False
    value_type: str | None = None  # "number" | "integer" | "string" | "date"
    min_value: float | None = None
    max_value: float | None = None
    allowed_values: tuple[str, ...] = ()
    regex: str | None = None
    trim_whitespace: bool = False
    normalize_case: str | None = None  # "upper" | "lower" | "title"


@dataclass(frozen=True)
class PivotExpectationRule:
    pivot_name: str
    target_sheet: str | None = None
    expected_page_filters: dict[str, str] = field(default_factory=dict)
    auto_expand_source: bool = True
    refresh: bool = True


@dataclass(frozen=True)
class RulesConfig:
    formula_columns: tuple[FormulaColumnRule, ...] = ()
    data_validations: tuple[DataValidationRule, ...] = ()
    pivot_expectations: tuple[PivotExpectationRule, ...] = ()
    fix_inconsistent_formulas: bool = False
    auto_expand_pivots: bool = True
    refresh_pivots: bool = True
