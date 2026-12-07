"""Explicit correction planner converting AnalysisResult into CorrectionPlan."""

from __future__ import annotations

from excelguard.models import (
    AnalysisResult,
    CorrectionPlan,
    Finding,
    FindingKind,
    FixAction,
    PlannedFix,
    RulesConfig,
)

COM_ONLY_ACTIONS = {
    FixAction.UPDATE_PIVOT_FILTER,
    FixAction.EXPAND_PIVOT_SOURCE,
    FixAction.REFRESH_PIVOT,
}


def build_correction_plan(
    analysis: AnalysisResult,
    *,
    com_available: bool,
    rules: RulesConfig | None = None,
) -> CorrectionPlan:
    """Create a deterministic, minimal, fail-safe CorrectionPlan from an AnalysisResult."""
    inspection = analysis.inspection
    active_rules = rules or RulesConfig()

    if not inspection.format_supported or inspection.is_encrypted or not inspection.is_valid_zip:
        return CorrectionPlan(
            source_path=analysis.path,
            original_sha256=inspection.sha256,
            planned_fixes=(),
            manual_review_findings=analysis.findings,
            requires_com=False,
            no_changes_needed=False,
            blocked_reason=inspection.error_message or "File non apribile o non supportato.",
        )

    planned: list[PlannedFix] = []
    manual: list[Finding] = []
    requires_com = inspection.has_complex_features

    # Coalesce multiple auto-fixable findings targeting the same cell (e.g. trim + normalize_case)
    cell_fix_candidates: dict[tuple[str, str], list[Finding]] = {}
    other_findings: list[Finding] = []

    for finding in analysis.findings:
        if (
            finding.auto_fixable
            and finding.proposed_action is not None
            and finding.expected_value is not None
            and finding.proposed_action not in COM_ONLY_ACTIONS
        ):
            cell_fix_candidates.setdefault((finding.sheet, finding.location), []).append(finding)
        else:
            other_findings.append(finding)

    for (sheet, location), group in cell_fix_candidates.items():
        # Order: TRIM_WHITESPACE -> NORMALIZE_CASE -> formula fixes
        last = group[-1]
        first = group[0]
        action = last.proposed_action
        assert action is not None
        planned.append(
            PlannedFix(
                action=action,
                sheet=sheet,
                location=location,
                description="; ".join(f.message for f in group),
                before=first.current_value,
                after=last.expected_value or "",
                metadata=dict(last.metadata),
            )
        )

    has_pivot_fix = False
    for finding in other_findings:
        if (
            finding.auto_fixable
            and finding.proposed_action is not None
            and finding.expected_value is not None
        ):
            if finding.proposed_action in COM_ONLY_ACTIONS:
                requires_com = True
                has_pivot_fix = True
            planned.append(
                PlannedFix(
                    action=finding.proposed_action,
                    sheet=finding.sheet,
                    location=finding.location,
                    description=finding.message,
                    before=finding.current_value,
                    after=finding.expected_value,
                    metadata=dict(finding.metadata),
                )
            )
        else:
            manual.append(finding)

    # If workbook has pivots and we fixed cell values/formulas that might feed a pivot,
    # also refresh pivots if configured (only when other changes are already planned!).
    if inspection.pivots and planned and not has_pivot_fix and active_rules.refresh_pivots:
        requires_com = True
        for pt in inspection.pivots:
            planned.append(
                PlannedFix(
                    action=FixAction.REFRESH_PIVOT,
                    sheet=pt.target_sheet or "(Pivot)",
                    location=pt.name,
                    description=f"Aggiorna tabella pivot '{pt.name}' dopo le correzioni.",
                    before="non aggiornata",
                    after="aggiornata",
                    metadata={"pivot_name": pt.name, "target_sheet": pt.target_sheet},
                )
            )

    # Fail-safe gate: if COM is required (complex features or pivot fixes) and COM is unavailable,
    # move planned fixes to manual review so openpyxl NEVER strips pivots, charts, or macros.
    if planned and requires_com and not com_available:
        for pf in planned:
            manual.append(
                Finding(
                    kind=(
                        FindingKind.PIVOT_ISSUE
                        if pf.action in COM_ONLY_ACTIONS
                        else FindingKind.FORMULA_ERROR
                    ),
                    severity=finding_severity_for_action(pf.action),
                    sheet=pf.sheet,
                    location=pf.location,
                    message=(
                        f"{pf.description} (Richiede Microsoft Excel COM nativo per "
                        "preservare pivot/grafici/macro)."
                    ),
                    auto_fixable=False,
                    current_value=pf.before,
                    expected_value=pf.after,
                )
            )
        planned = []

    no_changes_needed = len(planned) == 0 and len(manual) == 0
    return CorrectionPlan(
        source_path=analysis.path,
        original_sha256=inspection.sha256,
        planned_fixes=tuple(planned),
        manual_review_findings=tuple(manual),
        requires_com=requires_com,
        no_changes_needed=no_changes_needed,
    )


def finding_severity_for_action(action: FixAction):
    from excelguard.models import Severity

    if action in (FixAction.RESTORE_MISSING_FORMULA, FixAction.REPAIR_BROKEN_FORMULA):
        return Severity.ERROR
    return Severity.WARNING
