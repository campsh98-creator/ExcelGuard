"""Data models for the ExcelGuard v0.2 Local Excel Copilot."""

from __future__ import annotations

import uuid
from dataclasses import dataclass, field
from enum import StrEnum
from pathlib import Path
from typing import Any

from excelguard.models import ValidationResult


class OperationType(StrEnum):
    SELECT_COLUMNS = "SELECT_COLUMNS"
    FILTER_ROWS = "FILTER_ROWS"
    CLEAN_DATA = "CLEAN_DATA"
    DEDUPLICATE = "DEDUPLICATE"
    SORT_ROWS = "SORT_ROWS"
    CALCULATE_COLUMN = "CALCULATE_COLUMN"
    GROUP_AGGREGATE = "GROUP_AGGREGATE"
    MERGE_WORKBOOKS = "MERGE_WORKBOOKS"
    CREATE_SHEET = "CREATE_SHEET"
    ADD_CHART = "ADD_CHART"
    ADD_PIVOT = "ADD_PIVOT"


class AmbiguitySeverity(StrEnum):
    WARNING = "WARNING"
    BLOCKING = "BLOCKING"


@dataclass(frozen=True)
class ColumnProfile:
    name: str
    inferred_type: str  # "date" | "number" | "category" | "text"
    non_null_count: int
    distinct_values: tuple[str, ...] = ()
    years: tuple[int, ...] = ()
    undefined_count: int = 0


@dataclass(frozen=True)
class SheetProfile:
    name: str
    header_row: int
    row_count: int
    columns: tuple[ColumnProfile, ...] = ()

    @property
    def column_names(self) -> tuple[str, ...]:
        return tuple(c.name for c in self.columns)


@dataclass(frozen=True)
class WorkbookProfile:
    path: Path
    sha256: str
    sheets: tuple[SheetProfile, ...] = ()
    selected_sheet: str | None = None

    @property
    def primary_sheet(self) -> SheetProfile | None:
        if self.selected_sheet is not None:
            return next((s for s in self.sheets if s.name == self.selected_sheet), None)
        if not self.sheets:
            return None
        return max(self.sheets, key=lambda s: (s.row_count, len(s.columns)))


@dataclass(frozen=True)
class OperationSpec:
    op: OperationType
    params: dict[str, Any] = field(default_factory=dict)
    description: str = ""
    target_dataset: str = "main"
    output_dataset: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "op": self.op.value,
            "params": self.params,
            "description": self.description,
            "target_dataset": self.target_dataset,
            "output_dataset": self.output_dataset,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> OperationSpec:
        return cls(
            op=OperationType(str(data["op"])),
            params=dict(data.get("params") or {}),
            description=str(data.get("description") or ""),
            target_dataset=str(data.get("target_dataset") or "main"),
            output_dataset=data.get("output_dataset"),
        )


@dataclass(frozen=True)
class Ambiguity:
    code: str
    severity: AmbiguitySeverity
    message: str
    field: str | None = None
    candidates: tuple[str, ...] = ()

    def to_dict(self) -> dict[str, Any]:
        return {
            "code": self.code,
            "severity": self.severity.value,
            "message": self.message,
            "field": self.field,
            "candidates": list(self.candidates),
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> Ambiguity:
        return cls(
            code=str(data["code"]),
            severity=AmbiguitySeverity(str(data["severity"])),
            message=str(data["message"]),
            field=data.get("field"),
            candidates=tuple(str(c) for c in (data.get("candidates") or ())),
        )


@dataclass(frozen=True)
class ExecutionPlan:
    plan_id: str
    mode: str  # "new_workbook" | "transform_existing"
    source_workbooks: tuple[Path, ...]
    output_filename: str
    language: str  # "it" | "en"
    operations: tuple[OperationSpec, ...] = ()
    ambiguities: tuple[Ambiguity, ...] = ()
    unsupported_requests: tuple[str, ...] = ()
    interpretation_source: str = "deterministic"
    raw_instruction: str = ""
    warnings: tuple[str, ...] = ()
    # One (sheet, header row, file digest) per source workbook, in source order.
    source_tables: tuple[tuple[str, int, str], ...] = ()
    review_digest: str | None = None

    @property
    def has_blocking_ambiguities(self) -> bool:
        return bool(self.unsupported_requests) or any(
            a.severity == AmbiguitySeverity.BLOCKING for a in self.ambiguities
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "plan_id": self.plan_id,
            "mode": self.mode,
            "source_workbooks": [str(p) for p in self.source_workbooks],
            "output_filename": self.output_filename,
            "language": self.language,
            "operations": [op.to_dict() for op in self.operations],
            "ambiguities": [a.to_dict() for a in self.ambiguities],
            "unsupported_requests": list(self.unsupported_requests),
            "interpretation_source": self.interpretation_source,
            "raw_instruction": self.raw_instruction,
            "warnings": list(self.warnings),
            "source_tables": [list(table) for table in self.source_tables],
            "review_digest": self.review_digest,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> ExecutionPlan:
        return cls(
            plan_id=str(data.get("plan_id") or uuid.uuid4().hex[:12]),
            mode=str(data.get("mode") or "new_workbook"),
            source_workbooks=tuple(Path(p) for p in (data.get("source_workbooks") or ())),
            output_filename=str(data.get("output_filename") or "Copilot_Output.xlsx"),
            language=str(data.get("language") or "it"),
            operations=tuple(OperationSpec.from_dict(o) for o in (data.get("operations") or ())),
            ambiguities=tuple(Ambiguity.from_dict(a) for a in (data.get("ambiguities") or ())),
            unsupported_requests=tuple(str(u) for u in (data.get("unsupported_requests") or ())),
            interpretation_source=str(data.get("interpretation_source") or "deterministic"),
            raw_instruction=str(data.get("raw_instruction") or ""),
            warnings=tuple(str(w) for w in (data.get("warnings") or ())),
            source_tables=tuple(
                (str(sheet), int(row), str(digest))
                for sheet, row, digest in data.get("source_tables", ())
            ),
            review_digest=data.get("review_digest"),
        )


@dataclass(frozen=True)
class CopilotRunResult:
    plan: ExecutionPlan
    output_path: Path | None
    source_sha256s: dict[str, str]
    output_sha256: str | None
    sheets_created: tuple[str, ...]
    filtered_row_count: int
    summary_headers: tuple[str, ...]
    summary_rows: tuple[tuple[Any, ...], ...]
    validation: ValidationResult
    used_com: bool
    elapsed_seconds: float
    warnings: tuple[str, ...] = ()
    error_detail: str | None = None
