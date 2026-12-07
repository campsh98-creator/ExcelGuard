"""Native Microsoft Excel COM automation driver (Windows only)."""

from __future__ import annotations

import gc
import importlib.util
import sys
from pathlib import Path
from typing import Any

from openpyxl.utils.cell import coordinate_to_tuple

from excelguard.models import AppliedFix, CorrectionPlan, FixAction, PlannedFix


class ComUnavailableError(RuntimeError):
    """Raised when Microsoft Excel COM cannot be initialized."""


def is_excel_com_available() -> bool:
    """Return True if running on Windows with pywin32 and Excel installed."""
    if sys.platform != "win32":
        return False
    if importlib.util.find_spec("win32com.client") is None:
        return False
    if importlib.util.find_spec("pythoncom") is None:
        return False

    try:
        import winreg

        for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            for subkey in (
                r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe",
                r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\excel.exe",
            ):
                try:
                    with winreg.OpenKey(hive, subkey) as key:
                        exe_path, _ = winreg.QueryValueEx(key, "")
                        if exe_path and Path(str(exe_path)).exists():
                            return True
                except OSError:
                    continue
    except Exception:
        return False
    return False


class ExcelSession:
    """Isolated headless Excel COM session with deterministic CoInitialize/Quit cleanup."""

    def __init__(self) -> None:
        self._pythoncom: Any = None
        self._coinit_done = False
        self.app: Any = None
        self._process_handle: Any = None

    def __enter__(self) -> ExcelSession:
        if sys.platform != "win32":
            raise ComUnavailableError("Excel COM è supportato solo su Windows.")
        try:
            import pythoncom
            import pywintypes
            import win32api
            import win32com.client
            import win32con
            import win32process
        except ImportError as exc:
            raise ComUnavailableError(f"pywin32 non disponibile: {exc}") from exc

        self._pythoncom = pythoncom
        pythoncom.CoInitialize()
        self._coinit_done = True

        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            self.app = excel
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False
            excel.EnableEvents = False
            excel.AskToUpdateLinks = False
            excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
            try:
                _, pid = win32process.GetWindowThreadProcessId(excel.Hwnd)
                self._process_handle = win32api.OpenProcess(win32con.SYNCHRONIZE, False, pid)
            except (OSError, pywintypes.error):
                pass
        except Exception as exc:
            self.__exit__(type(exc), exc, exc.__traceback__)
            raise ComUnavailableError(f"Impossibile avviare Excel COM: {exc}") from exc
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        if self.app is not None:
            try:
                while self.app.Workbooks.Count > 0:
                    self.app.Workbooks(1).Close(SaveChanges=False)
            except Exception:
                pass
            gc.collect()
            try:
                self.app.Quit()
            except Exception:
                pass
            self.app = None
        gc.collect()
        if self._coinit_done and self._pythoncom is not None:
            try:
                self._pythoncom.CoUninitialize()
            except Exception:
                pass
            self._coinit_done = False
        if self._process_handle is not None:
            import win32event

            try:
                win32event.WaitForSingleObject(self._process_handle, 3000)
            finally:
                self._process_handle.Close()
                self._process_handle = None


def _find_pivot_table(wb: Any, pivot_name: str, target_sheet: str | None) -> Any | None:
    sheets = [wb.Worksheets(target_sheet)] if target_sheet else list(wb.Worksheets)
    for ws in sheets:
        try:
            for pt in ws.PivotTables():
                if str(pt.Name) == pivot_name:
                    return pt
        except Exception:
            continue
    return None


def _to_abs_range(ref: str) -> str:
    start_str, end_str = ref.split(":", 1)
    r1, c1 = coordinate_to_tuple(start_str.replace("$", ""))
    r2, c2 = coordinate_to_tuple(end_str.replace("$", ""))
    from openpyxl.utils import get_column_letter

    return f"${get_column_letter(c1)}${r1}:${get_column_letter(c2)}${r2}"


def _format_source_data(source_sheet: str, ref: str) -> str:
    escaped_sheet = source_sheet.replace("'", "''")
    abs_ref = _to_abs_range(ref)
    return f"'{escaped_sheet}'!{abs_ref}"


def _apply_single_fix(wb: Any, fix: PlannedFix) -> AppliedFix:
    if fix.action in (FixAction.RESTORE_MISSING_FORMULA, FixAction.REPAIR_BROKEN_FORMULA):
        ws = wb.Worksheets(fix.sheet)
        ws.Range(fix.location).Formula = fix.after
        return AppliedFix(
            action=fix.action,
            sheet=fix.sheet,
            location=fix.location,
            before=fix.before,
            after=fix.after,
            succeeded=True,
            detail="Formula applicata tramite Excel COM.",
        )

    if fix.action in (FixAction.TRIM_WHITESPACE, FixAction.NORMALIZE_CASE):
        ws = wb.Worksheets(fix.sheet)
        ws.Range(fix.location).Value = fix.after
        return AppliedFix(
            action=fix.action,
            sheet=fix.sheet,
            location=fix.location,
            before=fix.before,
            after=fix.after,
            succeeded=True,
            detail="Valore normalizzato tramite Excel COM.",
        )

    if fix.action == FixAction.EXPAND_PIVOT_SOURCE:
        pivot_name = str(fix.metadata.get("pivot_name", fix.location))
        target_sheet = fix.metadata.get("target_sheet")
        source_sheet = str(fix.metadata["source_sheet"])
        new_ref = str(fix.metadata["new_ref"])
        pt = _find_pivot_table(wb, pivot_name, target_sheet)
        if pt is None:
            return AppliedFix(
                action=fix.action,
                sheet=fix.sheet,
                location=fix.location,
                before=fix.before,
                after=fix.after,
                succeeded=False,
                detail=f"Pivot '{pivot_name}' non trovata.",
            )
        source_data = _format_source_data(source_sheet, new_ref)
        try:
            new_cache = wb.PivotCaches().Create(SourceType=1, SourceData=source_data)
            pt.ChangePivotCache(new_cache)
        except Exception:
            pt.PivotCache().SourceData = source_data
        pt.RefreshTable()
        return AppliedFix(
            action=fix.action,
            sheet=fix.sheet,
            location=fix.location,
            before=fix.before,
            after=fix.after,
            succeeded=True,
            detail=f"Origine dati pivot estesa a {source_data}.",
        )

    if fix.action == FixAction.UPDATE_PIVOT_FILTER:
        pivot_name = str(fix.metadata["pivot_name"])
        target_sheet = fix.metadata.get("target_sheet")
        field_name = str(fix.metadata["field_name"])
        pt = _find_pivot_table(wb, pivot_name, target_sheet)
        if pt is None:
            return AppliedFix(
                action=fix.action,
                sheet=fix.sheet,
                location=fix.location,
                before=fix.before,
                after=fix.after,
                succeeded=False,
                detail=f"Pivot '{pivot_name}' non trovata.",
            )
        pf = pt.PivotFields(field_name)
        available = [str(item.Name) for item in pf.PivotItems()]
        if fix.after not in available:
            return AppliedFix(
                action=fix.action,
                sheet=fix.sheet,
                location=fix.location,
                before=fix.before,
                after=fix.after,
                succeeded=False,
                detail=(
                    f"Elemento '{fix.after}' non presente nel campo '{field_name}'. "
                    f"Disponibili: {available}"
                ),
            )
        pf.ClearAllFilters()
        pf.CurrentPage = fix.after
        pt.RefreshTable()
        return AppliedFix(
            action=fix.action,
            sheet=fix.sheet,
            location=fix.location,
            before=fix.before,
            after=fix.after,
            succeeded=True,
            detail=f"Filtro pagina '{field_name}' impostato su '{fix.after}'.",
        )

    if fix.action == FixAction.REFRESH_PIVOT:
        pivot_name = str(fix.metadata.get("pivot_name", fix.location))
        target_sheet = fix.metadata.get("target_sheet")
        pt = _find_pivot_table(wb, pivot_name, target_sheet)
        if pt is None:
            return AppliedFix(
                action=fix.action,
                sheet=fix.sheet,
                location=fix.location,
                before=fix.before,
                after=fix.after,
                succeeded=False,
                detail=f"Pivot '{pivot_name}' non trovata per refresh.",
            )
        pt.RefreshTable()
        return AppliedFix(
            action=fix.action,
            sheet=fix.sheet,
            location=fix.location,
            before=fix.before,
            after=fix.after,
            succeeded=True,
            detail=f"Pivot '{pivot_name}' aggiornata.",
        )

    return AppliedFix(
        action=fix.action,
        sheet=fix.sheet,
        location=fix.location,
        before=fix.before,
        after=fix.after,
        succeeded=False,
        detail=f"Azione non gestita via COM: {fix.action}",
    )


def apply_fixes_via_com(work_path: Path, plan: CorrectionPlan) -> list[AppliedFix]:
    """Apply planned corrections to an isolated temporary copy using Microsoft Excel COM."""
    applied: list[AppliedFix] = []
    with ExcelSession() as session:
        excel = session.app
        wb = excel.Workbooks.Open(
            str(work_path.resolve()),
            UpdateLinks=0,
            ReadOnly=False,
            IgnoreReadOnlyRecommended=True,
        )
        try:
            for fix in plan.planned_fixes:
                applied.append(_apply_single_fix(wb, fix))

            try:
                excel.CalculateFullRebuild()
            except Exception:
                excel.CalculateFull()

            wb.Save()
        finally:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
            wb = excel = None
            gc.collect()
    return applied
