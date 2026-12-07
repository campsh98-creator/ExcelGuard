"""Large interactive Excel spreadsheet preview with formula inspector and sheet tabs."""

from __future__ import annotations

import os
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter
from PySide6.QtCore import (
    QAbstractTableModel,
    QModelIndex,
    QSortFilterProxyModel,
    Qt,
    Signal,
)
from PySide6.QtGui import QColor, QFont, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPushButton,
    QScrollArea,
    QStackedWidget,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from excelguard.ui.icons import render_icon, render_pixmap
from excelguard.ui.theme import DARK_PALETTE, ThemePalette

_MAX_PREVIEW_ROWS = 1500
_MAX_PREVIEW_COLS = 50
_EXCEL_ERRORS = frozenset({"#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!"})
_INVALID_INDEX = QModelIndex()


@dataclass(frozen=True)
class SheetTableData:
    name: str
    headers: list[str]
    rows: list[list[Any]]
    formulas: list[list[str | None]]
    total_rows: int
    total_cols: int
    formula_count: int
    truncated: bool


@dataclass(frozen=True)
class WorkbookPreviewData:
    path: Path
    sheets: list[SheetTableData]
    error: str | None = None


def load_workbook_preview(path: Path) -> WorkbookPreviewData:
    """Load values and formulas safely via read-only dual-pass openpyxl."""
    wb_val = None
    wb_f = None
    try:
        wb_val = openpyxl.load_workbook(path, data_only=True, read_only=True)
        wb_f = openpyxl.load_workbook(path, data_only=False, read_only=True)
        sheets: list[SheetTableData] = []
        for sname in wb_val.sheetnames:
            ws_val = wb_val[sname]
            ws_f = wb_f[sname] if sname in wb_f.sheetnames else None

            raw_val_rows: list[tuple[Any, ...]] = []
            truncated = False
            for idx, row in enumerate(ws_val.iter_rows(values_only=True)):
                if idx >= _MAX_PREVIEW_ROWS:
                    truncated = True
                    break
                raw_val_rows.append(tuple(row[:_MAX_PREVIEW_COLS]))

            raw_f_rows: list[tuple[Any, ...]] = []
            if ws_f is not None:
                for idx, row in enumerate(ws_f.iter_rows(values_only=True)):
                    if idx >= _MAX_PREVIEW_ROWS:
                        break
                    raw_f_rows.append(tuple(row[:_MAX_PREVIEW_COLS]))

            max_cols = max(
                (len(r) for r in raw_val_rows),
                default=0,
            )
            max_cols = min(max(max_cols, 1), _MAX_PREVIEW_COLS)

            if not raw_val_rows:
                sheets.append(
                    SheetTableData(
                        name=sname,
                        headers=["A"],
                        rows=[],
                        formulas=[],
                        total_rows=0,
                        total_cols=0,
                        formula_count=0,
                        truncated=False,
                    )
                )
                continue

            first_row = raw_val_rows[0]
            headers = [
                f"{get_column_letter(c)} · {str(first_row[c - 1]).strip()[:22]}"
                if c - 1 < len(first_row) and first_row[c - 1] is not None
                and str(first_row[c - 1]).strip()
                else get_column_letter(c)
                for c in range(1, max_cols + 1)
            ]

            rows: list[list[Any]] = []
            formulas: list[list[str | None]] = []
            formula_count = 0
            for r_idx, vrow in enumerate(raw_val_rows):
                frow = raw_f_rows[r_idx] if r_idx < len(raw_f_rows) else ()
                row_vals: list[Any] = []
                row_forms: list[str | None] = []
                for c_idx in range(max_cols):
                    val = vrow[c_idx] if c_idx < len(vrow) else None
                    fval = frow[c_idx] if c_idx < len(frow) else None
                    fstr = fval if isinstance(fval, str) and fval.startswith("=") else None
                    if fstr is not None:
                        formula_count += 1
                    row_vals.append(val)
                    row_forms.append(fstr)
                rows.append(row_vals)
                formulas.append(row_forms)

            sheets.append(
                SheetTableData(
                    name=sname,
                    headers=headers,
                    rows=rows,
                    formulas=formulas,
                    total_rows=ws_val.max_row or len(rows),
                    total_cols=ws_val.max_column or max_cols,
                    formula_count=formula_count,
                    truncated=truncated,
                )
            )
        return WorkbookPreviewData(path=path, sheets=sheets)
    except Exception as exc:
        return WorkbookPreviewData(path=path, sheets=[], error=str(exc))
    finally:
        for wb in (wb_val, wb_f):
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass


class SpreadsheetTableModel(QAbstractTableModel):
    """Fast model displaying values or formulas with Excel-aware cell styling."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._sheet: SheetTableData | None = None
        self._show_formulas = False
        self._palette = DARK_PALETTE
        self._bold_font = QFont("Segoe UI", 9, QFont.Weight.DemiBold)
        self._mono_font = QFont("Cascadia Code", 9)

    def set_palette(self, palette: ThemePalette) -> None:
        self._palette = palette
        if self._sheet and self._sheet.rows and self._sheet.headers:
            tl = self.index(0, 0)
            br = self.index(len(self._sheet.rows) - 1, len(self._sheet.headers) - 1)
            self.dataChanged.emit(tl, br)

    def set_sheet(self, sheet: SheetTableData | None) -> None:
        self.beginResetModel()
        self._sheet = sheet
        self.endResetModel()

    def set_show_formulas(self, show: bool) -> None:
        if self._show_formulas == show:
            return
        self._show_formulas = show
        if self._sheet and self._sheet.rows:
            tl = self.index(0, 0)
            br = self.index(len(self._sheet.rows) - 1, len(self._sheet.headers) - 1)
            self.dataChanged.emit(tl, br)

    def rowCount(self, parent: QModelIndex = _INVALID_INDEX) -> int:
        if parent.isValid() or self._sheet is None:
            return 0
        return len(self._sheet.rows)

    def columnCount(self, parent: QModelIndex = _INVALID_INDEX) -> int:
        if parent.isValid() or self._sheet is None:
            return 0
        return len(self._sheet.headers)

    def headerData(
        self, section: int, orientation: Qt.Orientation, role: int = Qt.ItemDataRole.DisplayRole
    ) -> Any:
        if role != Qt.ItemDataRole.DisplayRole or self._sheet is None:
            return None
        if orientation == Qt.Orientation.Horizontal:
            if 0 <= section < len(self._sheet.headers):
                return self._sheet.headers[section]
            return get_column_letter(section + 1)
        return str(section + 1)

    def cell_info(self, row: int, col: int) -> tuple[str, Any, str | None]:
        coord = f"{get_column_letter(col + 1)}{row + 1}"
        if self._sheet is None or not (0 <= row < len(self._sheet.rows)):
            return coord, None, None
        r = self._sheet.rows[row]
        f = self._sheet.formulas[row]
        val = r[col] if col < len(r) else None
        form = f[col] if col < len(f) else None
        return coord, val, form

    def data(self, index: QModelIndex, role: int = Qt.ItemDataRole.DisplayRole) -> Any:
        if not index.isValid() or self._sheet is None:
            return None
        row, col = index.row(), index.column()
        val = self._sheet.rows[row][col]
        formula = self._sheet.formulas[row][col]

        if role == Qt.ItemDataRole.DisplayRole:
            if self._show_formulas and formula is not None:
                return formula
            if val is None:
                return ""
            if isinstance(val, float):
                return f"{val:,.2f}" if abs(val - round(val)) > 1e-9 else f"{int(round(val)):,}"
            if isinstance(val, int) and not isinstance(val, bool):
                return f"{val:,}"
            return str(val)

        if role == Qt.ItemDataRole.TextAlignmentRole:
            if not self._show_formulas and isinstance(val, (int, float)) and not isinstance(
                val, bool
            ):
                return int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            return int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

        if role == Qt.ItemDataRole.FontRole:
            if row == 0:
                return self._bold_font
            if self._show_formulas and formula is not None:
                return self._mono_font
            first_cell = str(self._sheet.rows[row][0] or "").lower()
            if "totale" in first_cell or "grand total" in first_cell:
                return self._bold_font
            return None

        if role == Qt.ItemDataRole.BackgroundRole:
            if isinstance(val, str) and val.strip() in _EXCEL_ERRORS:
                return QColor(self._palette.error_soft)
            if formula is not None:
                return QColor(self._palette.formula_cell_bg)
            if row == 0:
                return QColor(self._palette.surface_alt)
            return None

        if role == Qt.ItemDataRole.ForegroundRole:
            if isinstance(val, str) and val.strip() in _EXCEL_ERRORS:
                return QColor(self._palette.error)
            if formula is not None and self._show_formulas:
                return QColor(self._palette.accent_text)
            if row == 0:
                return QColor(self._palette.text_primary)
            return None

        if role == Qt.ItemDataRole.ToolTipRole:
            coord = f"{get_column_letter(col + 1)}{row + 1}"
            if formula is not None:
                return f"{coord} | Formula: {formula} | Valore: {val}"
            return f"{coord}: {val}" if val is not None else coord

        return None


class _MultiColFilterProxy(QSortFilterProxyModel):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._query = ""

    def set_query(self, query: str) -> None:
        self._query = query.strip().casefold()
        self.invalidateFilter()

    def filterAcceptsRow(self, source_row: int, source_parent: QModelIndex) -> bool:
        if not self._query:
            return True
        if source_row == 0:
            return True
        model = self.sourceModel()
        if model is None:
            return True
        cols = model.columnCount(source_parent)
        for c in range(cols):
            idx = model.index(source_row, c, source_parent)
            txt = str(model.data(idx, Qt.ItemDataRole.DisplayRole) or "").casefold()
            if self._query in txt:
                return True
        return False


class SpreadsheetPreviewPane(QWidget):
    """Right-hand large interactive workbook preview with sheet tabs and inspector."""

    open_workbook_requested = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("PreviewPane")
        self._palette = DARK_PALETTE
        self._source_paths: list[Path] = []
        self._output_path: Path | None = None
        self._cache: dict[str, WorkbookPreviewData] = {}
        self._active_path: Path | None = None
        self._active_sheet: str = ""
        self._search_action_added = False

        self._model = SpreadsheetTableModel(self)
        self._proxy = _MultiColFilterProxy(self)
        self._proxy.setSourceModel(self._model)

        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # Row 1: Title + File Pills + Meta + Open in Excel
        hdr = QWidget()
        hdr.setObjectName("PreviewHeader")
        hdr_lay = QHBoxLayout(hdr)
        hdr_lay.setContentsMargins(12, 7, 12, 7)
        hdr_lay.setSpacing(6)

        self.lbl_title = QLabel("Anteprima Foglio")
        self.lbl_title.setObjectName("TitleLabel")
        hdr_lay.addWidget(self.lbl_title)

        self.source_pills_layout = QHBoxLayout()
        self.source_pills_layout.setSpacing(4)
        hdr_lay.addLayout(self.source_pills_layout)
        hdr_lay.addStretch(1)

        self.lbl_meta = QLabel("—")
        self.lbl_meta.setObjectName("BadgeNeutral")
        hdr_lay.addWidget(self.lbl_meta)

        self.btn_open_excel = QPushButton("Apri in Excel")
        self.btn_open_excel.setObjectName("GhostBtn")
        self.btn_open_excel.setEnabled(False)
        self.btn_open_excel.clicked.connect(self._open_active_in_excel)
        hdr_lay.addWidget(self.btn_open_excel)
        root.addWidget(hdr)

        # Row 2: Search + Values/Formulas + Formula Inspector Bar
        fbar = QWidget()
        fbar.setObjectName("FormulaBar")
        fbar_lay = QHBoxLayout(fbar)
        fbar_lay.setContentsMargins(12, 5, 12, 5)
        fbar_lay.setSpacing(6)

        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("Cerca celle…")
        self.search_input.setClearButtonEnabled(True)
        self.search_input.setMaximumWidth(160)
        self.search_input.textChanged.connect(self._proxy.set_query)
        fbar_lay.addWidget(self.search_input)

        self.btn_values = QPushButton("Valori")
        self.btn_values.setObjectName("PillBtn")
        self.btn_values.setCheckable(True)
        self.btn_values.setChecked(True)
        self.btn_formulas = QPushButton("Formule")
        self.btn_formulas.setObjectName("PillBtn")
        self.btn_formulas.setCheckable(True)
        mode_grp = QButtonGroup(self)
        mode_grp.setExclusive(True)
        mode_grp.addButton(self.btn_values)
        mode_grp.addButton(self.btn_formulas)
        self.btn_values.clicked.connect(lambda: self._model.set_show_formulas(False))
        self.btn_formulas.clicked.connect(lambda: self._model.set_show_formulas(True))
        fbar_lay.addWidget(self.btn_values)
        fbar_lay.addWidget(self.btn_formulas)

        sep = QFrame()
        sep.setFrameShape(QFrame.Shape.VLine)
        fbar_lay.addWidget(sep)

        self.lbl_coord = QLabel("A1")
        self.lbl_coord.setObjectName("BadgeAccent")
        self.lbl_coord.setMinimumWidth(42)
        self.lbl_coord.setAlignment(Qt.AlignmentFlag.AlignCenter)
        fbar_lay.addWidget(self.lbl_coord)

        self.lbl_fx = QLabel("fx")
        self.lbl_fx.setObjectName("SubtleLabel")
        fbar_lay.addWidget(self.lbl_fx)

        self.lbl_formula_val = QLabel("Seleziona una cella per ispezionare valore o formula")
        self.lbl_formula_val.setObjectName("MutedLabel")
        self.lbl_formula_val.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        fbar_lay.addWidget(self.lbl_formula_val, 1)
        root.addWidget(fbar)

        # Stacked Empty vs Table View
        self.stack = QStackedWidget()
        root.addWidget(self.stack, 1)

        # Page 0: Empty state
        empty = QWidget()
        empty_lay = QVBoxLayout(empty)
        empty_lay.setAlignment(Qt.AlignmentFlag.AlignCenter)
        empty_lay.setSpacing(10)
        self.empty_icon = QLabel()
        self.empty_icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        empty_lay.addWidget(self.empty_icon)

        empty_title = QLabel("Nessun workbook selezionato")
        empty_title.setObjectName("TitleLabel")
        empty_title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        empty_lay.addWidget(empty_title)

        empty_sub = QLabel(
            "Trascina un file .xlsx/.xlsm qui oppure selezionalo per ispezionare\n"
            "fogli, formule live e valori ricalcolati."
        )
        empty_sub.setObjectName("MutedLabel")
        empty_sub.setAlignment(Qt.AlignmentFlag.AlignCenter)
        empty_lay.addWidget(empty_sub)

        btn_pick = QPushButton("Apri file Excel…")
        btn_pick.setObjectName("PrimaryBtn")
        btn_pick.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_pick.clicked.connect(self.open_workbook_requested.emit)
        empty_lay.addWidget(btn_pick, 0, Qt.AlignmentFlag.AlignCenter)
        self.stack.addWidget(empty)

        # Page 1: Interactive Table
        table_wrap = QWidget()
        table_lay = QVBoxLayout(table_wrap)
        table_lay.setContentsMargins(0, 0, 0, 0)
        table_lay.setSpacing(0)

        self.table = QTableView()
        self.table.setModel(self._proxy)
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QTableView.SelectionBehavior.SelectItems)
        self.table.setSelectionMode(QTableView.SelectionMode.ExtendedSelection)
        self.table.setEditTriggers(QTableView.EditTrigger.NoEditTriggers)
        self.table.setWordWrap(False)
        self.table.verticalHeader().setDefaultSectionSize(25)
        self.table.verticalHeader().setMinimumWidth(36)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.table.horizontalHeader().setStretchLastSection(False)
        self.table.selectionModel().currentChanged.connect(self._on_current_cell_changed)
        copy_sc = QShortcut(QKeySequence.StandardKey.Copy, self.table)
        copy_sc.activated.connect(self.copy_selection_tsv)
        table_lay.addWidget(self.table, 1)

        # Bottom sheet tabs bar
        self.tabs_bar = QWidget()
        self.tabs_bar.setObjectName("SheetTabsBar")
        tabs_outer = QHBoxLayout(self.tabs_bar)
        tabs_outer.setContentsMargins(8, 5, 8, 5)
        tabs_outer.setSpacing(4)
        self.tabs_scroll = QScrollArea()
        self.tabs_scroll.setWidgetResizable(True)
        self.tabs_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.tabs_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.tabs_scroll.setFixedHeight(32)
        self.tabs_inner = QWidget()
        self.tabs_layout = QHBoxLayout(self.tabs_inner)
        self.tabs_layout.setContentsMargins(0, 0, 0, 0)
        self.tabs_layout.setSpacing(4)
        self.tabs_layout.addStretch(1)
        self.tabs_scroll.setWidget(self.tabs_inner)
        tabs_outer.addWidget(self.tabs_scroll, 1)
        table_lay.addWidget(self.tabs_bar)

        self.stack.addWidget(table_wrap)
        self.stack.setCurrentIndex(0)

    def set_sources(self, paths: list[Path]) -> None:
        self._source_paths = [Path(p) for p in paths]
        for p in self._source_paths:
            self._cache.pop(str(p), None)
        if self._output_path and self._output_path.exists():
            self._rebuild_file_pills()
            return
        if self._source_paths:
            self.show_workbook(self._source_paths[0])
        else:
            self._output_path = None
            self._active_path = None
            self._rebuild_file_pills()
            self.stack.setCurrentIndex(0)
            self.btn_open_excel.setEnabled(False)
            self.lbl_meta.setText("—")

    def set_output_workbook(self, path: Path | None, *, select: bool = True) -> None:
        self._output_path = Path(path) if path else None
        if self._output_path:
            self._cache.pop(str(self._output_path), None)
        if select and self._output_path and self._output_path.is_file():
            self.show_workbook(self._output_path)
        else:
            self._rebuild_file_pills()

    def show_workbook(self, path: Path, sheet_name: str | None = None) -> None:
        target = Path(path)
        if not target.is_file():
            return
        key = str(target)
        data = self._cache.get(key)
        if data is None:
            data = load_workbook_preview(target)
            self._cache[key] = data
        self._active_path = target
        self._rebuild_file_pills()
        self.btn_open_excel.setEnabled(True)

        if data.error or not data.sheets:
            self._model.set_sheet(None)
            self.lbl_meta.setText("Errore anteprima")
            self.lbl_formula_val.setText(data.error or "Workbook vuoto")
            self._rebuild_sheet_tabs([])
            self.stack.setCurrentIndex(1)
            return

        chosen = sheet_name if sheet_name and any(s.name == sheet_name for s in data.sheets) else (
            data.sheets[0].name
        )
        self._select_sheet(chosen)
        self.stack.setCurrentIndex(1)

    def _rebuild_file_pills(self) -> None:
        while self.source_pills_layout.count():
            item = self.source_pills_layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.hide()
                w.setParent(None)
                w.deleteLater()

        candidates: list[tuple[str, Path]] = []
        for idx, p in enumerate(self._source_paths[:2]):
            tag = (
                f"Input {idx + 1}"
                if len(self._source_paths) > 1
                else "Input"
            )
            candidates.append((tag, p))
        if self._output_path and self._output_path.is_file():
            candidates.append(("Output AI", self._output_path))

        for label, path in candidates:
            btn = QPushButton(label.replace("&", "&&"))
            btn.setObjectName("PillBtn")
            btn.setToolTip(path.name)
            btn.setCheckable(True)
            btn.setChecked(self._active_path == path)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.clicked.connect(lambda _c=False, p=path: self.show_workbook(p))
            self.source_pills_layout.addWidget(btn)

    def _rebuild_sheet_tabs(self, sheet_names: list[str]) -> None:
        while self.tabs_layout.count():
            item = self.tabs_layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.hide()
                w.setParent(None)
                w.deleteLater()

        for sname in sheet_names:
            btn = QPushButton(sname.replace("&", "&&"))
            btn.setObjectName("SheetTabBtn")
            btn.setCheckable(True)
            btn.setChecked(sname == self._active_sheet)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.clicked.connect(lambda _c=False, s=sname: self._select_sheet(s))
            self.tabs_layout.addWidget(btn)
        self.tabs_layout.addStretch(1)

    def _select_sheet(self, sheet_name: str) -> None:
        if self._active_path is None:
            return
        data = self._cache.get(str(self._active_path))
        if not data:
            return
        sheet = next((s for s in data.sheets if s.name == sheet_name), None)
        if sheet is None:
            return
        self._active_sheet = sheet.name
        self._model.set_sheet(sheet)
        self._rebuild_sheet_tabs([s.name for s in data.sheets])

        meta_parts = [f"{sheet.total_rows} righe", f"{sheet.total_cols} col"]
        if sheet.formula_count:
            meta_parts.append(f"{sheet.formula_count} formule")
        if sheet.truncated:
            meta_parts.append(f"prime {_MAX_PREVIEW_ROWS}")
        self.lbl_meta.setText(" · ".join(meta_parts))

        for c in range(len(sheet.headers)):
            self.table.resizeColumnToContents(c)
            w = self.table.columnWidth(c)
            self.table.setColumnWidth(c, max(64, min(w + 14, 195)))

        if sheet.rows:
            first_idx = self._proxy.index(0, 0)
            self.table.setCurrentIndex(first_idx)
            self._on_current_cell_changed(first_idx, QModelIndex())

    def _on_current_cell_changed(self, current: QModelIndex, _prev: QModelIndex) -> None:
        if not current.isValid():
            return
        src = self._proxy.mapToSource(current)
        coord, val, formula = self._model.cell_info(src.row(), src.column())
        self.lbl_coord.setText(coord)
        if formula:
            val_txt = "" if val is None else f"  →  {val}"
            self.lbl_formula_val.setText(f"{formula}{val_txt}")
        elif val is None or val == "":
            self.lbl_formula_val.setText("(vuota)")
        else:
            self.lbl_formula_val.setText(str(val))

    def copy_selection_tsv(self) -> None:
        indexes = self.table.selectionModel().selectedIndexes()
        if not indexes:
            return
        rows_map: dict[int, dict[int, str]] = {}
        for idx in indexes:
            rows_map.setdefault(idx.row(), {})[idx.column()] = str(
                self._proxy.data(idx, Qt.ItemDataRole.DisplayRole) or ""
            )
        min_c = min(idx.column() for idx in indexes)
        max_c = max(idx.column() for idx in indexes)
        lines = [
            "\t".join(rows_map[r].get(c, "") for c in range(min_c, max_c + 1))
            for r in sorted(rows_map)
        ]
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText("\n".join(lines))

    def _open_active_in_excel(self) -> None:
        if self._active_path and self._active_path.exists() and sys.platform == "win32":
            os.startfile(str(self._active_path))  # noqa: S606

    def current_row_count(self) -> int:
        return self._proxy.rowCount()

    def current_sheet_names(self) -> list[str]:
        if self._active_path is None:
            return []
        data = self._cache.get(str(self._active_path))
        return [s.name for s in data.sheets] if data else []

    def apply_theme(self, palette: ThemePalette) -> None:
        self._palette = palette
        self._model.set_palette(palette)
        self.empty_icon.setPixmap(render_pixmap("spreadsheet", palette.accent, 42))
        self.btn_open_excel.setIcon(render_icon("external_link", palette.text_secondary, 14))
        if not self._search_action_added:
            self.search_input.addAction(
                render_icon("search", palette.text_muted, 14),
                QLineEdit.ActionPosition.LeadingPosition,
            )
            self._search_action_added = True
