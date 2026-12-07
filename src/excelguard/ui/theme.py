"""Design tokens, QSS stylesheet builder, and Windows DWM theme helper."""

from __future__ import annotations

import ctypes
import sys
from dataclasses import dataclass
from enum import StrEnum

from PySide6.QtWidgets import QWidget


class ThemeMode(StrEnum):
    DARK = "dark"
    LIGHT = "light"


@dataclass(frozen=True)
class ThemePalette:
    """Color and typography tokens for Studio Light and Obsidian Dark."""

    mode: ThemeMode
    canvas: str
    sidebar: str
    card: str
    surface_alt: str
    hover: str
    border: str
    border_strong: str
    text_primary: str
    text_secondary: str
    text_muted: str
    accent: str
    accent_hover: str
    accent_soft: str
    accent_text: str
    success: str
    success_soft: str
    warning: str
    warning_soft: str
    error: str
    error_soft: str
    info: str
    info_soft: str
    code_bg: str
    selection_bg: str
    user_bubble: str
    table_alt: str
    formula_cell_bg: str


LIGHT_PALETTE = ThemePalette(
    mode=ThemeMode.LIGHT,
    canvas="#F8F9FB",
    sidebar="#F2F4F7",
    card="#FFFFFF",
    surface_alt="#F4F6F9",
    hover="#EAECEF",
    border="#E4E7EC",
    border_strong="#CBD5E1",
    text_primary="#101828",
    text_secondary="#475467",
    text_muted="#667085",
    accent="#4F46E5",
    accent_hover="#4338CA",
    accent_soft="#EEF2FF",
    accent_text="#3730A3",
    success="#059669",
    success_soft="#ECFDF5",
    warning="#D97706",
    warning_soft="#FFFBEB",
    error="#DC2626",
    error_soft="#FEF2F2",
    info="#0284C7",
    info_soft="#F0F9FF",
    code_bg="#F8FAFC",
    selection_bg="#E0E7FF",
    user_bubble="#F1F5F9",
    table_alt="#FAFBFD",
    formula_cell_bg="#F5F7FF",
)

DARK_PALETTE = ThemePalette(
    mode=ThemeMode.DARK,
    canvas="#0E1015",
    sidebar="#13161D",
    card="#171B24",
    surface_alt="#1C212D",
    hover="#232938",
    border="#262C3A",
    border_strong="#374151",
    text_primary="#F3F4F6",
    text_secondary="#9CA3AF",
    text_muted="#6B7280",
    accent="#6366F1",
    accent_hover="#818CF8",
    accent_soft="#1E1F3B",
    accent_text="#C7D2FE",
    success="#10B981",
    success_soft="#06281E",
    warning="#F59E0B",
    warning_soft="#2D1F08",
    error="#F87171",
    error_soft="#2D1215",
    info="#38BDF8",
    info_soft="#0B2233",
    code_bg="#11141B",
    selection_bg="#262B4E",
    user_bubble="#1E2432",
    table_alt="#1A1F2A",
    formula_cell_bg="#1B1F36",
)


def get_palette(mode: ThemeMode | str) -> ThemePalette:
    if str(mode).lower() == ThemeMode.LIGHT:
        return LIGHT_PALETTE
    return DARK_PALETTE


def apply_windows_titlebar_theme(window: QWidget, dark: bool) -> None:
    """Enable Windows 11/10 DWM immersive dark mode on the native window handle."""
    if sys.platform != "win32":
        return
    try:
        hwnd = int(window.winId())
        if not hwnd:
            return
        value = ctypes.c_int(1 if dark else 0)
        dwmapi = ctypes.windll.dwmapi
        for attr in (20, 19):  # DWMWA_USE_IMMERSIVE_DARK_MODE (Win11 / Win10 1903+)
            res = dwmapi.DwmSetWindowAttribute(
                ctypes.c_void_p(hwnd),
                ctypes.c_uint(attr),
                ctypes.byref(value),
                ctypes.sizeof(value),
            )
            if res == 0:
                break
    except Exception:
        pass


def build_stylesheet(p: ThemePalette) -> str:
    """Generate cohesive QSS stylesheet for all ExcelGuard modern widgets."""
    return f"""
QWidget {{
    font-family: "Segoe UI", "Inter", system-ui, sans-serif;
    font-size: 13px;
    color: {p.text_primary};
}}

QMainWindow, QDialog, QWidget#MainCanvas {{
    background-color: {p.canvas};
}}

QWidget#SidebarPanel {{
    background-color: {p.sidebar};
    border-right: 1px solid {p.border};
}}

QWidget#HeaderBar {{
    background-color: {p.canvas};
    border-bottom: 1px solid {p.border};
}}

QWidget#PreviewPane {{
    background-color: {p.card};
    border-left: 1px solid {p.border};
}}

QWidget#PreviewHeader, QWidget#SheetTabsBar, QWidget#FormulaBar {{
    background-color: {p.surface_alt};
    border-bottom: 1px solid {p.border};
}}

QWidget#SheetTabsBar {{
    border-top: 1px solid {p.border};
    border-bottom: none;
}}

QSplitter::handle {{
    background-color: {p.border};
    width: 1px;
    height: 1px;
}}

QSplitter::handle:hover {{
    background-color: {p.accent};
}}

QScrollArea {{
    background: transparent;
    border: none;
}}

QScrollArea > QWidget > QWidget {{
    background: transparent;
}}

QLabel#TitleLabel {{
    font-size: 15px;
    font-weight: 600;
    color: {p.text_primary};
}}

QLabel#SectionTitle {{
    font-size: 11px;
    font-weight: 600;
    color: {p.text_muted};
    letter-spacing: 0.5px;
}}

QLabel#MutedLabel {{
    font-size: 12px;
    color: {p.text_secondary};
}}

QLabel#SubtleLabel {{
    font-size: 11px;
    color: {p.text_muted};
}}

QLabel#HeroTitle {{
    font-size: 22px;
    font-weight: 700;
    color: {p.text_primary};
}}

QLabel#HeroSubtitle {{
    font-size: 13px;
    color: {p.text_secondary};
}}

/* Cards & Surfaces */
QFrame#Card, QFrame#ResultCard, QFrame#ProgressCard, QFrame#ComposerCard,
QFrame#WelcomeDropZone, QFrame#StatCard, QFrame#ConsentBanner {{
    background-color: {p.card};
    border: 1px solid {p.border};
    border-radius: 12px;
}}

QFrame#ComposerCard {{
    border-radius: 14px;
    border: 1px solid {p.border_strong};
}}

QFrame#WelcomeDropZone {{
    border: 1.5px dashed {p.border_strong};
    background-color: {p.surface_alt};
    border-radius: 14px;
}}

QFrame#UserBubble {{
    background-color: {p.user_bubble};
    border: 1px solid {p.border};
    border-radius: 12px;
}}

QFrame#DiagnosticsBox {{
    background-color: {p.surface_alt};
    border: 1px solid {p.border};
    border-radius: 10px;
}}

QFrame#AttachmentChip {{
    background-color: {p.surface_alt};
    border: 1px solid {p.border};
    border-radius: 8px;
}}

QFrame#DropOverlay {{
    background-color: {p.accent_soft};
    border: 2px dashed {p.accent};
    border-radius: 16px;
}}

/* Sidebar Items */
QPushButton#SidebarNavBtn {{
    background-color: transparent;
    border: none;
    border-radius: 8px;
    padding: 5px 4px;
    font-size: 11px;
    font-weight: 500;
    color: {p.text_secondary};
    text-align: center;
}}

QPushButton#SidebarNavBtn:hover {{
    background-color: {p.hover};
    color: {p.text_primary};
}}

QPushButton#SidebarNavBtn:checked {{
    background-color: {p.card};
    color: {p.text_primary};
    border: 1px solid {p.border};
    font-weight: 600;
}}

QFrame#SidebarItemCard {{
    background-color: transparent;
    border: 1px solid transparent;
    border-radius: 8px;
}}

QFrame#SidebarItemCard:hover {{
    background-color: {p.hover};
}}

QFrame#SidebarItemCard[active="true"] {{
    background-color: {p.card};
    border: 1px solid {p.border};
}}

/* Buttons */
QPushButton {{
    background-color: {p.surface_alt};
    color: {p.text_primary};
    border: 1px solid {p.border};
    border-radius: 8px;
    padding: 6px 12px;
    font-weight: 500;
}}

QPushButton:hover {{
    background-color: {p.hover};
    border-color: {p.border_strong};
}}

QPushButton:disabled {{
    color: {p.text_muted};
    background-color: {p.surface_alt};
    border-color: {p.border};
}}

QPushButton#PrimaryBtn {{
    background-color: {p.accent};
    color: #FFFFFF;
    border: 1px solid {p.accent};
    border-radius: 8px;
    padding: 7px 14px;
    font-weight: 600;
}}

QPushButton#PrimaryBtn:hover {{
    background-color: {p.accent_hover};
    border-color: {p.accent_hover};
}}

QPushButton#PrimaryBtn:disabled {{
    background-color: {p.border};
    border-color: {p.border};
    color: {p.text_muted};
}}

QPushButton#DangerBtn {{
    background-color: {p.error_soft};
    color: {p.error};
    border: 1px solid {p.error};
    border-radius: 8px;
    padding: 6px 12px;
    font-weight: 600;
}}

QPushButton#GhostBtn {{
    background-color: transparent;
    color: {p.text_secondary};
    border: 1px solid transparent;
    border-radius: 8px;
    padding: 5px 9px;
}}

QPushButton#GhostBtn:hover {{
    background-color: {p.hover};
    color: {p.text_primary};
}}

QPushButton#IconBtn {{
    background-color: transparent;
    border: 1px solid transparent;
    border-radius: 8px;
    padding: 5px;
}}

QPushButton#IconBtn:hover {{
    background-color: {p.hover};
    border-color: {p.border};
}}

QPushButton#PillBtn {{
    background-color: {p.surface_alt};
    color: {p.text_secondary};
    border: 1px solid {p.border};
    border-radius: 14px;
    padding: 4px 10px;
    font-size: 12px;
}}

QPushButton#PillBtn:hover {{
    background-color: {p.hover};
    color: {p.text_primary};
}}

QPushButton#PillBtn:checked {{
    background-color: {p.accent_soft};
    color: {p.accent_text};
    border-color: {p.accent};
    font-weight: 600;
}}

QPushButton#SheetTabBtn {{
    background-color: transparent;
    color: {p.text_secondary};
    border: 1px solid transparent;
    border-radius: 6px;
    padding: 4px 10px;
    font-size: 12px;
}}

QPushButton#SheetTabBtn:hover {{
    background-color: {p.hover};
    color: {p.text_primary};
}}

QPushButton#SheetTabBtn:checked {{
    background-color: {p.card};
    color: {p.accent_text};
    border: 1px solid {p.border_strong};
    font-weight: 600;
}}

QPushButton#StarterChip {{
    background-color: {p.card};
    color: {p.text_secondary};
    border: 1px solid {p.border};
    border-radius: 10px;
    padding: 8px 12px;
    text-align: left;
    font-size: 12px;
}}

QPushButton#StarterChip:hover {{
    background-color: {p.hover};
    color: {p.text_primary};
    border-color: {p.accent};
}}

/* Status & Info Badges */
QLabel#BadgeNeutral {{
    background-color: {p.surface_alt};
    color: {p.text_secondary};
    border: 1px solid {p.border};
    border-radius: 10px;
    padding: 2px 8px;
    font-size: 11px;
    font-weight: 600;
}}

QLabel#BadgeSuccess {{
    background-color: {p.success_soft};
    color: {p.success};
    border: 1px solid {p.success};
    border-radius: 10px;
    padding: 2px 8px;
    font-size: 11px;
    font-weight: 700;
}}

QLabel#BadgeWarning {{
    background-color: {p.warning_soft};
    color: {p.warning};
    border: 1px solid {p.warning};
    border-radius: 10px;
    padding: 2px 8px;
    font-size: 11px;
    font-weight: 700;
}}

QLabel#BadgeError {{
    background-color: {p.error_soft};
    color: {p.error};
    border: 1px solid {p.error};
    border-radius: 10px;
    padding: 2px 8px;
    font-size: 11px;
    font-weight: 700;
}}

QLabel#BadgeAccent {{
    background-color: {p.accent_soft};
    color: {p.accent_text};
    border: 1px solid {p.accent};
    border-radius: 10px;
    padding: 2px 8px;
    font-size: 11px;
    font-weight: 600;
}}

QLabel#BadgeInfo {{
    background-color: {p.info_soft};
    color: {p.info};
    border: 1px solid {p.info};
    border-radius: 10px;
    padding: 2px 8px;
    font-size: 11px;
    font-weight: 600;
}}

/* Inputs */
QLineEdit, QComboBox {{
    background-color: {p.card};
    color: {p.text_primary};
    border: 1px solid {p.border};
    border-radius: 8px;
    padding: 5px 10px;
    min-height: 20px;
}}

QLineEdit:focus, QComboBox:focus {{
    border-color: {p.accent};
}}

QComboBox::drop-down {{
    border: none;
    width: 20px;
}}

QComboBox QAbstractItemView {{
    background-color: {p.card};
    color: {p.text_primary};
    border: 1px solid {p.border_strong};
    selection-background-color: {p.accent_soft};
    selection-color: {p.text_primary};
    outline: 0;
}}

QPlainTextEdit#ComposerInput {{
    background-color: transparent;
    color: {p.text_primary};
    border: none;
    padding: 4px 2px;
    font-size: 13px;
}}

QPlainTextEdit#CodeViewer, QPlainTextEdit#LogViewer {{
    background-color: {p.code_bg};
    color: {p.text_primary};
    border: 1px solid {p.border};
    border-radius: 8px;
    padding: 8px;
    font-family: "Cascadia Code", "Consolas", monospace;
    font-size: 12px;
}}

/* Spreadsheet & Data Tables */
QTableView {{
    background-color: {p.card};
    alternate-background-color: {p.table_alt};
    color: {p.text_primary};
    gridline-color: {p.border};
    border: none;
    selection-background-color: {p.selection_bg};
    selection-color: {p.text_primary};
    font-size: 12px;
}}

QTableView::item {{
    padding: 2px 6px;
}}

QHeaderView {{
    background-color: {p.surface_alt};
    border: none;
}}

QHeaderView::section {{
    background-color: {p.surface_alt};
    color: {p.text_secondary};
    border: none;
    border-right: 1px solid {p.border};
    border-bottom: 1px solid {p.border};
    padding: 5px 8px;
    font-size: 11px;
    font-weight: 600;
}}

QTableCornerButton::section {{
    background-color: {p.surface_alt};
    border: none;
    border-right: 1px solid {p.border};
    border-bottom: 1px solid {p.border};
}}

/* Tabs inside drawers & settings */
QTabWidget::pane {{
    border: 1px solid {p.border};
    border-radius: 8px;
    background-color: {p.card};
    top: -1px;
}}

QTabBar::tab {{
    background-color: transparent;
    color: {p.text_secondary};
    padding: 6px 12px;
    border: none;
    border-bottom: 2px solid transparent;
    font-size: 12px;
    font-weight: 500;
}}

QTabBar::tab:hover {{
    color: {p.text_primary};
}}

QTabBar::tab:selected {{
    color: {p.accent_text};
    border-bottom: 2px solid {p.accent};
    font-weight: 600;
}}

/* Progress Bar */
QProgressBar {{
    background-color: {p.surface_alt};
    border: 1px solid {p.border};
    border-radius: 4px;
    height: 6px;
    text-align: center;
}}

QProgressBar::chunk {{
    background-color: {p.accent};
    border-radius: 3px;
}}

/* Scrollbars */
QScrollBar:vertical {{
    background: transparent;
    width: 8px;
    margin: 2px;
}}

QScrollBar::handle:vertical {{
    background: {p.border_strong};
    border-radius: 4px;
    min-height: 28px;
}}

QScrollBar::handle:vertical:hover {{
    background: {p.text_muted};
}}

QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical,
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{
    background: none;
    height: 0px;
}}

QScrollBar:horizontal {{
    background: transparent;
    height: 8px;
    margin: 2px;
}}

QScrollBar::handle:horizontal {{
    background: {p.border_strong};
    border-radius: 4px;
    min-width: 28px;
}}

QScrollBar::handle:horizontal:hover {{
    background: {p.text_muted};
}}

QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal,
QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{
    background: none;
    width: 0px;
}}

/* Menus */
QMenu {{
    background-color: {p.card};
    border: 1px solid {p.border_strong};
    border-radius: 8px;
    padding: 4px;
}}

QMenu::item {{
    padding: 6px 14px;
    border-radius: 6px;
}}

QMenu::item:selected {{
    background-color: {p.accent_soft};
    color: {p.accent_text};
}}
"""
