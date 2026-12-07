"""Subtle animations, pulsing status dot, and collapsible container."""

from __future__ import annotations

from PySide6.QtCore import (
    QEasingCurve,
    QPropertyAnimation,
    Qt,
    QTimer,
    Signal,
)
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import (
    QHBoxLayout,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from excelguard.ui.icons import render_icon
from excelguard.ui.theme import ThemePalette


class PulsingDot(QWidget):
    """Subtle breathing status dot used while an AI run is executing."""

    def __init__(self, color: str = "#6366F1", parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._color = QColor(color)
        self._phase = 0.0
        self._direction = 1.0
        self._active = False
        self.setFixedSize(14, 14)
        self._timer = QTimer(self)
        self._timer.setInterval(45)
        self._timer.timeout.connect(self._tick)

    def set_color(self, color: str) -> None:
        self._color = QColor(color)
        self.update()

    def start(self) -> None:
        self._active = True
        if not self._timer.isActive():
            self._timer.start()
        self.update()

    def stop(self) -> None:
        self._active = False
        self._timer.stop()
        self._phase = 0.5
        self.update()

    def _tick(self) -> None:
        self._phase += 0.07 * self._direction
        if self._phase >= 1.0:
            self._phase = 1.0
            self._direction = -1.0
        elif self._phase <= 0.15:
            self._phase = 0.15
            self._direction = 1.0
        self.update()

    def paintEvent(self, _event: object) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        halo = QColor(self._color)
        halo.setAlphaF(0.28 * self._phase if self._active else 0.15)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(halo)
        painter.drawEllipse(1, 1, 12, 12)

        core = QColor(self._color)
        core.setAlphaF(0.65 + 0.35 * self._phase if self._active else 1.0)
        painter.setBrush(core)
        painter.drawEllipse(4, 4, 6, 6)


class CollapsibleSection(QWidget):
    """Expandable/collapsible section with smooth height animation."""

    toggled = Signal(bool)

    def __init__(self, title: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._expanded = False
        self._icon_color = "#9CA3AF"
        self._anim: QPropertyAnimation | None = None

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(4)

        self.toggle_btn = QPushButton(title)
        self.toggle_btn.setObjectName("GhostBtn")
        self.toggle_btn.setCheckable(True)
        self.toggle_btn.setChecked(False)
        self.toggle_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.toggle_btn.clicked.connect(self._on_clicked)

        hdr = QHBoxLayout()
        hdr.setContentsMargins(0, 0, 0, 0)
        hdr.addWidget(self.toggle_btn)
        hdr.addStretch(1)
        root.addLayout(hdr)

        self.content = QWidget()
        self.content.setMaximumHeight(0)
        self.content.setVisible(False)
        self.content_layout = QVBoxLayout(self.content)
        self.content_layout.setContentsMargins(0, 4, 0, 0)
        self.content_layout.setSpacing(6)
        root.addWidget(self.content)

    def set_title(self, title: str) -> None:
        self.toggle_btn.setText(title)

    def is_expanded(self) -> bool:
        return self._expanded

    def set_expanded(self, expanded: bool, *, animate: bool = True) -> None:
        if self._expanded == expanded and self.content.isVisible() == expanded:
            return
        self._expanded = expanded
        self.toggle_btn.setChecked(expanded)
        self._update_chevron()

        if not animate:
            self.content.setVisible(expanded)
            self.content.setMaximumHeight(16777215 if expanded else 0)
            self.toggled.emit(expanded)
            return

        if expanded:
            self.content.setVisible(True)
            target = max(120, self.content.sizeHint().height() + 12)
            start = 0
        else:
            start = max(self.content.height(), 1)
            target = 0

        anim = QPropertyAnimation(self.content, b"maximumHeight", self)
        anim.setDuration(180)
        anim.setStartValue(start)
        anim.setEndValue(target)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)

        def finish() -> None:
            if self._expanded:
                self.content.setMaximumHeight(16777215)
            else:
                self.content.setVisible(False)

        anim.finished.connect(finish)
        self._anim = anim
        anim.start()
        self.toggled.emit(expanded)

    def _on_clicked(self) -> None:
        self.set_expanded(not self._expanded, animate=True)

    def _update_chevron(self) -> None:
        icon_name = "chevron_down" if self._expanded else "chevron_right"
        self.toggle_btn.setIcon(render_icon(icon_name, self._icon_color, 14))

    def apply_theme(self, palette: ThemePalette) -> None:
        self._icon_color = palette.text_secondary
        self._update_chevron()


def fade_in_widget(_widget: QWidget, _duration_ms: int = 160) -> None:
    """Safe no-op hook (avoids Qt6 Windows QGraphicsOpacityEffect crash on repolish)."""
    return None
