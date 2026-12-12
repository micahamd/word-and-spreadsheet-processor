"""HiDPI-aware Fluent System Icons for WordRibbon."""

from __future__ import annotations

import json
from pathlib import Path
from PySide6.QtSvg import QSvgRenderer
from typing import Callable, Dict, Tuple

from PySide6.QtCore import QPointF, QRect, QRectF, QSize, Qt
from PySide6.QtGui import (
    QColor,
    QFont,
    QGuiApplication,
    QIcon,
    QIconEngine,
    QPainter,
    QPen,
    QPixmap,
    QPolygonF,
)

_ICON_CACHE: Dict[Tuple[str, int, str, str, bool], QIcon] = {}
_COLOR_ICON_CACHE: Dict[Tuple[str, str, str, int], QIcon] = {}

# Microsoft @fluentui/svg-icons 1.1.348, regular variants. See assets/icons/Fluent-LICENSE.txt.
_FLUENT = json.loads((Path(__file__).parent / "assets/icons/fluent.json").read_text(encoding="utf8"))


def _pen(color: QColor, width: float = 1.75) -> QPen:
    pen = QPen(color, width, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
    return pen


class _BaseVectorIconEngine(QIconEngine):
    """QIconEngine rendering vector draw commands at exact physical screen DPR without bitmap blur."""

    def __init__(
        self,
        draw_fn: Callable[[QPainter], None],
        clone_fn: Callable[[], "_BaseVectorIconEngine"],
        base_size: int = 16,
    ) -> None:
        super().__init__()
        self._draw_fn = draw_fn
        self._clone_fn = clone_fn
        self._base_size = max(12, int(base_size))

    def clone(self) -> QIconEngine:
        return self._clone_fn()

    def actualSize(self, size: QSize, mode: QIcon.Mode, state: QIcon.State) -> QSize:
        if size.isValid() and size.width() > 0 and size.height() > 0:
            return QSize(size)
        return QSize(self._base_size, self._base_size)

    def paint(self, painter: QPainter, rect: QRect, mode: QIcon.Mode, state: QIcon.State) -> None:
        w = max(1.0, float(rect.width()))
        h = max(1.0, float(rect.height()))
        painter.save()
        try:
            painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            painter.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
            painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
            f = painter.font()
            f.setHintingPreference(QFont.HintingPreference.PreferFullHinting)
            painter.setFont(f)
            if mode == QIcon.Mode.Disabled:
                painter.setOpacity(painter.opacity() * 0.40)
            painter.translate(rect.topLeft())
            painter.scale(w / 24.0, h / 24.0)
            self._draw_fn(painter)
        finally:
            painter.restore()

    def scaledPixmap(self, size: QSize, mode: QIcon.Mode, state: QIcon.State, scale: float) -> QPixmap:
        dpr = max(1.0, float(scale or 1.0))
        lw = max(1, int(size.width()) if size.width() > 0 else self._base_size)
        lh = max(1, int(size.height()) if size.height() > 0 else self._base_size)
        pw = max(1, int(round(lw * dpr)))
        ph = max(1, int(round(lh * dpr)))
        pix = QPixmap(pw, ph)
        pix.fill(Qt.GlobalColor.transparent)
        pix.setDevicePixelRatio(dpr)
        painter = QPainter(pix)
        self.paint(painter, QRect(0, 0, lw, lh), mode, state)
        painter.end()
        return pix

    def pixmap(self, size: QSize, mode: QIcon.Mode, state: QIcon.State) -> QPixmap:
        app = QGuiApplication.instance()
        scr = app.primaryScreen() if app is not None else None
        dpr = float(scr.devicePixelRatio()) if scr is not None else 1.0
        return self.scaledPixmap(size, mode, state, dpr)


def _make_vector_icon_engine(
    name: str,
    size: int,
    fg_col: QColor,
    acc_col: QColor,
) -> _BaseVectorIconEngine:
    color = acc_col if name in {"ai_chat", "ai_rewrite", "ai_populate", "ai_cell_ref", "chart"} else fg_col
    svg = _FLUENT.get(name, _FLUENT["commands"]).replace("<svg ", f'<svg fill="{color.name()}" ', 1)
    renderer = QSvgRenderer(svg.encode("utf8"))
    return _BaseVectorIconEngine(
        draw_fn=lambda painter: renderer.render(painter, QRectF(0, 0, 24, 24)),
        clone_fn=lambda: _make_vector_icon_engine(name, size, fg_col, acc_col),
        base_size=size,
    )


def get_ribbon_icon(
    name: str,
    size: int = 16,
    fg: str = "#1e293b",
    accent: str = "#5b21b6",
    is_dark: bool = False,
) -> QIcon:
    """Return a crisp, cached, theme-tinted HiDPI vector QIcon on a 24x24 grid."""
    key = (str(name), int(size), str(fg).lower(), str(accent).lower(), bool(is_dark))
    cached = _ICON_CACHE.get(key)
    if cached is not None:
        return cached

    fg_col = QColor(fg)
    if not fg_col.isValid():
        fg_col = QColor("#e2e8f0" if is_dark else "#1e293b")
    acc_col = QColor(accent)
    if not acc_col.isValid():
        acc_col = QColor("#60a5fa" if is_dark else "#5b21b6")
    engine = _make_vector_icon_engine(str(name), size, fg_col, acc_col)
    icon = QIcon(engine)
    _ICON_CACHE[key] = icon
    return icon


def make_color_bar_icon(
    bar_color: str,
    fg: str = "#1e293b",
    size: int = 16,
    mode: str = "swatch",
) -> QIcon:
    """Render a crisp font-color, highlight, or square swatch QIcon."""
    key = (str(bar_color).lower(), str(fg).lower(), str(mode), int(size))
    cached = _COLOR_ICON_CACHE.get(key)
    if cached is not None:
        return cached

    bar_col = QColor(bar_color)
    if not bar_col.isValid():
        bar_col = QColor("#dc2626")
    fg_col = QColor(fg)
    if not fg_col.isValid():
        fg_col = QColor("#1e293b")

    def _draw_color(p: QPainter) -> None:
        if mode == "font_color":
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(bar_col)
            p.drawRoundedRect(QRectF(3.0, 16.5, 18.0, 4.5), 1.2, 1.2)
            p.setPen(_pen(fg_col, 1.6))
            p.drawLine(QPointF(7.0, 13.5), QPointF(12.0, 3.5))
            p.drawLine(QPointF(12.0, 3.5), QPointF(17.0, 13.5))
            p.drawLine(QPointF(8.6, 10.2), QPointF(15.4, 10.2))
        elif mode == "highlight":
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(bar_col)
            p.drawRoundedRect(QRectF(3.0, 17.0, 18.0, 4.5), 1.2, 1.2)
            p.setPen(_pen(fg_col, 1.5))
            p.setBrush(QColor(bar_col.red(), bar_col.green(), bar_col.blue(), 110))
            marker = QPolygonF([
                QPointF(7.5, 13.5),
                QPointF(15.0, 4.0),
                QPointF(19.0, 7.2),
                QPointF(11.2, 15.0),
            ])
            p.drawPolygon(marker)
            p.drawLine(QPointF(6.5, 15.2), QPointF(9.5, 15.2))
        else:
            p.setPen(QPen(QColor("#64748b"), 1.5))
            p.setBrush(bar_col)
            p.drawRoundedRect(QRectF(3.0, 3.0, 18.0, 18.0), 3.0, 3.0)

    def _mk_engine() -> _BaseVectorIconEngine:
        return _BaseVectorIconEngine(draw_fn=_draw_color, clone_fn=_mk_engine, base_size=size)

    icon = QIcon(_mk_engine())
    _COLOR_ICON_CACHE[key] = icon
    return icon
