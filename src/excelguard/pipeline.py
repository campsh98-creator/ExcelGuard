"""Safe, reversible, atomic processing pipeline for a single Excel workbook."""

from __future__ import annotations

import os
import shutil
import tempfile
import time
from collections.abc import Callable
from pathlib import Path

from excelguard.analyzer import analyze_workbook
from excelguard.com_driver import apply_fixes_via_com, is_excel_com_available
from excelguard.models import (
    AnalysisResult,
    AppliedFix,
    ChangeRecord,
    CorrectionPlan,
    RulesConfig,
    ValidationCheck,
    ValidationResult,
    WorkbookReport,
    WorkbookStatus,
)
from excelguard.ooxml_inspector import sha256_file
from excelguard.openpyxl_fixer import UnsupportedWithoutComError, apply_fixes_via_openpyxl
from excelguard.planner import build_correction_plan
from excelguard.validator import validate_output

FixerFn = Callable[[Path, CorrectionPlan], list[AppliedFix]]


def _unique_output_path(output_dir: Path, filename: str, overwrite: bool) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    candidate = output_dir / filename
    if overwrite or not candidate.exists():
        return candidate
    stem = Path(filename).stem
    suffix = Path(filename).suffix
    idx = 1
    while True:
        alt = output_dir / f"{stem}_v{idx}{suffix}"
        if not alt.exists():
            return alt
        idx += 1


def _atomic_publish(src_file: Path, dest_file: Path) -> None:
    dest_file.parent.mkdir(parents=True, exist_ok=True)
    tmp_dest = dest_file.parent / f".{dest_file.name}.tmp.{os.getpid()}"
    try:
        shutil.copy2(src_file, tmp_dest)
        os.replace(tmp_dest, dest_file)
    finally:
        if tmp_dest.exists():
            try:
                tmp_dest.unlink()
            except OSError:
                pass


def analyze_only(
    path: Path, rules: RulesConfig | None = None
) -> tuple[AnalysisResult, CorrectionPlan]:
    """Run read-only analysis and planning without touching output files."""
    analysis = analyze_workbook(path, rules=rules)
    com_ok = is_excel_com_available()
    plan = build_correction_plan(analysis, com_available=com_ok, rules=rules)
    return analysis, plan


def process_workbook(
    source_path: Path,
    output_dir: Path,
    *,
    rules: RulesConfig | None = None,
    use_com: bool = True,
    overwrite: bool = False,
    custom_com_fixer: FixerFn | None = None,
) -> WorkbookReport:
    """Execute the full safe pipeline:
    Original -> SHA-256 -> Analyze -> Plan -> Isolated Copy -> Correct -> Validate -> Atomic Export.
    """
    t0 = time.perf_counter()
    active_rules = rules or RulesConfig()
    orig_sha = sha256_file(source_path)

    analysis = analyze_workbook(source_path, rules=active_rules)
    com_ok = bool(use_com and (custom_com_fixer is not None or is_excel_com_available()))
    plan = build_correction_plan(analysis, com_available=com_ok, rules=active_rules)

    # Blocked / corrupted / encrypted / unsupported files: never publish corrupted output as valid
    if plan.blocked_reason is not None:
        orig_ok = sha256_file(source_path) == orig_sha
        val = ValidationResult(
            status=WorkbookStatus.ERRORE,
            checks=(
                ValidationCheck(
                    name="original_immutability",
                    passed=orig_ok,
                    detail=(
                        "SHA-256 originale invariato."
                        if orig_ok
                        else "SHA-256 originale alterato."
                    ),
                ),
                ValidationCheck(
                    name="workbook_readable",
                    passed=False,
                    detail=plan.blocked_reason,
                ),
            ),
            original_sha256_verified=orig_ok,
            output_sha256=None,
            summary=plan.blocked_reason,
        )
        return WorkbookReport(
            source_path=source_path,
            output_path=None,
            original_sha256=orig_sha,
            output_sha256=None,
            status=WorkbookStatus.ERRORE,
            findings=analysis.findings,
            planned_fixes=(),
            applied_fixes=(),
            changes=(),
            validation=val,
            elapsed_seconds=time.perf_counter() - t0,
            used_com=False,
            error_detail=plan.blocked_reason,
        )

    final_output = _unique_output_path(output_dir, source_path.name, overwrite=overwrite)

    # Case 1: Clean workbook OR only manual-review items (no auto fixes) -> byte-identical copy
    if len(plan.planned_fixes) == 0:
        _atomic_publish(source_path, final_output)
        validation = validate_output(
            original_path=source_path,
            output_path=final_output,
            original_sha256=orig_sha,
            planned_fixes=(),
            manual_review_findings=plan.manual_review_findings,
            expected_unchanged=True,
            used_com=False,
        )
        return WorkbookReport(
            source_path=source_path,
            output_path=final_output,
            original_sha256=orig_sha,
            output_sha256=validation.output_sha256,
            status=validation.status,
            findings=analysis.findings,
            planned_fixes=(),
            applied_fixes=(),
            changes=(),
            validation=validation,
            elapsed_seconds=time.perf_counter() - t0,
            used_com=False,
        )

    # Case 2: Apply planned fixes on an isolated short temporary copy
    tmp_dir = Path(tempfile.mkdtemp(prefix="eg_"))
    used_com_flag = False
    applied_fixes: list[AppliedFix] = []
    try:
        # Short safe filename inside temp dir avoids Excel COM 250-char SourceData truncation
        work_copy = tmp_dir / f"work{source_path.suffix.lower()}"
        shutil.copy2(source_path, work_copy)

        if com_ok:
            used_com_flag = True
            fixer = custom_com_fixer or apply_fixes_via_com
            applied_fixes = fixer(work_copy, plan)
        else:
            applied_fixes = apply_fixes_via_openpyxl(work_copy, plan, analysis.inspection)

        if any(not af.succeeded for af in applied_fixes):
            failed_msgs = [af.detail for af in applied_fixes if not af.succeeded]
            raise RuntimeError("Correzione parziale o fallita: " + "; ".join(failed_msgs))

        # Validate temporary repaired copy BEFORE atomic publication
        pre_validation = validate_output(
            original_path=source_path,
            output_path=work_copy,
            original_sha256=orig_sha,
            planned_fixes=plan.planned_fixes,
            manual_review_findings=plan.manual_review_findings,
            expected_unchanged=False,
            used_com=used_com_flag,
        )
        if pre_validation.status == WorkbookStatus.ERRORE:
            raise RuntimeError(pre_validation.summary)

        _atomic_publish(work_copy, final_output)

        # Final independent check on the published artifact
        final_validation = validate_output(
            original_path=source_path,
            output_path=final_output,
            original_sha256=orig_sha,
            planned_fixes=plan.planned_fixes,
            manual_review_findings=plan.manual_review_findings,
            expected_unchanged=False,
            used_com=used_com_flag,
        )

        changes = tuple(
            ChangeRecord(
                sheet=af.sheet,
                location=af.location,
                action=af.action.value,
                before=af.before,
                after=af.after,
                validated=(
                    final_validation.status
                    in (WorkbookStatus.VALIDATO, WorkbookStatus.REVISIONE_MANUALE)
                ),
            )
            for af in applied_fixes
        )

        return WorkbookReport(
            source_path=source_path,
            output_path=final_output,
            original_sha256=orig_sha,
            output_sha256=final_validation.output_sha256,
            status=final_validation.status,
            findings=analysis.findings,
            planned_fixes=plan.planned_fixes,
            applied_fixes=tuple(applied_fixes),
            changes=changes,
            validation=final_validation,
            elapsed_seconds=time.perf_counter() - t0,
            used_com=used_com_flag,
        )

    except (Exception, UnsupportedWithoutComError) as exc:
        # Rollback: ensure temp copy is discarded (in finally) and original is untouched
        orig_ok = sha256_file(source_path) == orig_sha
        err_val = ValidationResult(
            status=WorkbookStatus.ERRORE,
            checks=(
                ValidationCheck(
                    name="original_immutability",
                    passed=orig_ok,
                    detail=(
                        "Originale intatto dopo rollback."
                        if orig_ok
                        else "SHA-256 originale modificato!"
                    ),
                ),
                ValidationCheck(
                    name="execution_and_rollback",
                    passed=False,
                    detail=f"Operazione annullata in sicurezza: {exc}",
                ),
            ),
            original_sha256_verified=orig_ok,
            output_sha256=None,
            summary=f"Errore durante la correzione (rollback eseguito): {exc}",
        )
        return WorkbookReport(
            source_path=source_path,
            output_path=None,
            original_sha256=orig_sha,
            output_sha256=None,
            status=WorkbookStatus.ERRORE,
            findings=analysis.findings,
            planned_fixes=plan.planned_fixes,
            applied_fixes=tuple(applied_fixes),
            changes=(),
            validation=err_val,
            elapsed_seconds=time.perf_counter() - t0,
            used_com=used_com_flag,
            error_detail=str(exc),
        )
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
