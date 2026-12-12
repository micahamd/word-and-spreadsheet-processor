"""HiDPI-aware pure-QPainter vector icon library for WordRibbon."""

from __future__ import annotations

from typing import Callable, Dict, Tuple

from PySide6.QtCore import QPointF, QRect, QRectF, QSize, Qt
from PySide6.QtGui import (
    QColor,
    QFont,
    QGuiApplication,
    QIcon,
    QIconEngine,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
    QPolygonF,
)

_ICON_CACHE: Dict[Tuple[str, int, str, str, bool], QIcon] = {}
_COLOR_ICON_CACHE: Dict[Tuple[str, str, str, int], QIcon] = {}

_DrawerFn = Callable[[QPainter, QColor, QColor, QColor, QColor, QColor], None]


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
    muted_col: QColor,
    ok_col: QColor,
    danger_col: QColor,
) -> _BaseVectorIconEngine:
    drawer = _DRAWERS.get(name, _draw_fallback)
    return _BaseVectorIconEngine(
        draw_fn=lambda p: drawer(p, fg_col, acc_col, muted_col, ok_col, danger_col),
        clone_fn=lambda: _make_vector_icon_engine(name, size, fg_col, acc_col, muted_col, ok_col, danger_col),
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
    muted_col = QColor("#94a3b8" if is_dark else "#64748b")
    ok_col = QColor("#4ade80" if is_dark else "#16a34a")
    danger_col = QColor("#f87171" if is_dark else "#dc2626")

    engine = _make_vector_icon_engine(str(name), int(size), fg_col, acc_col, muted_col, ok_col, danger_col)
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


# ---------------------------------------------------------------------- Drawers (24x24 grid)


def _draw_fallback(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.8))
    p.setBrush(acc)
    p.drawEllipse(QRectF(7.0, 7.0, 10.0, 10.0))


def _draw_new_doc(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.7))
    path = QPainterPath()
    path.moveTo(6.0, 3.5)
    path.lineTo(14.5, 3.5)
    path.lineTo(18.5, 7.5)
    path.lineTo(18.5, 20.5)
    path.lineTo(6.0, 20.5)
    path.closeSubpath()
    p.drawPath(path)
    p.drawLine(QPointF(14.5, 3.5), QPointF(14.5, 7.5))
    p.drawLine(QPointF(14.5, 7.5), QPointF(18.5, 7.5))
    p.setPen(_pen(acc, 1.8))
    p.drawLine(QPointF(12.2, 11.0), QPointF(12.2, 17.0))
    p.drawLine(QPointF(9.2, 14.0), QPointF(15.2, 14.0))


def _draw_new_sheet(p: QPainter, fg: QColor, acc: QColor, _m: QColor, ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawRoundedRect(QRectF(3.5, 4.0, 17.0, 16.0), 2.0, 2.0)
    p.setPen(_pen(ok, 1.4))
    p.drawLine(QPointF(3.5, 9.0), QPointF(20.5, 9.0))
    p.drawLine(QPointF(9.5, 4.0), QPointF(9.5, 20.0))
    p.setPen(_pen(fg, 1.3))
    p.drawLine(QPointF(3.5, 14.5), QPointF(20.5, 14.5))
    p.drawLine(QPointF(15.0, 9.0), QPointF(15.0, 20.0))


def _draw_open_folder(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.7))
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 40))
    folder = QPainterPath()
    folder.moveTo(3.5, 7.0)
    folder.lineTo(9.0, 7.0)
    folder.lineTo(11.0, 9.5)
    folder.lineTo(20.5, 9.5)
    folder.lineTo(20.5, 19.0)
    folder.lineTo(3.5, 19.0)
    folder.closeSubpath()
    p.drawPath(folder)
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawLine(QPointF(5.5, 12.5), QPointF(19.0, 12.5))


def _draw_save(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.7))
    path = QPainterPath()
    path.moveTo(4.0, 4.0)
    path.lineTo(16.5, 4.0)
    path.lineTo(20.0, 7.5)
    path.lineTo(20.0, 20.0)
    path.lineTo(4.0, 20.0)
    path.closeSubpath()
    p.drawPath(path)
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 55))
    p.drawRect(QRectF(7.5, 4.0, 7.5, 5.2))
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawRoundedRect(QRectF(7.0, 13.0, 10.0, 7.0), 1.0, 1.0)


def _draw_export_doc(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.7))
    p.drawRoundedRect(QRectF(4.0, 4.0, 12.0, 16.0), 1.8, 1.8)
    p.setPen(_pen(acc, 1.9))
    p.drawLine(QPointF(11.5, 12.0), QPointF(20.0, 12.0))
    p.drawLine(QPointF(17.0, 9.0), QPointF(20.2, 12.0))
    p.drawLine(QPointF(17.0, 15.0), QPointF(20.2, 12.0))


def _draw_undo(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.9))
    path = QPainterPath()
    path.moveTo(6.0, 9.5)
    path.lineTo(14.0, 9.5)
    path.cubicTo(18.5, 9.5, 19.5, 16.5, 14.0, 16.5)
    path.lineTo(9.0, 16.5)
    p.drawPath(path)
    p.setPen(_pen(acc, 2.0))
    p.drawLine(QPointF(9.5, 6.0), QPointF(5.5, 9.5))
    p.drawLine(QPointF(9.5, 13.0), QPointF(5.5, 9.5))


def _draw_redo(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.9))
    path = QPainterPath()
    path.moveTo(18.0, 9.5)
    path.lineTo(10.0, 9.5)
    path.cubicTo(5.5, 9.5, 4.5, 16.5, 10.0, 16.5)
    path.lineTo(15.0, 16.5)
    p.drawPath(path)
    p.setPen(_pen(acc, 2.0))
    p.drawLine(QPointF(14.5, 6.0), QPointF(18.5, 9.5))
    p.drawLine(QPointF(14.5, 13.0), QPointF(18.5, 9.5))


def _draw_find(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.85))
    p.drawEllipse(QRectF(4.2, 4.2, 11.2, 11.2))
    p.setPen(_pen(acc, 2.1))
    p.drawLine(QPointF(13.8, 13.8), QPointF(19.5, 19.5))


def _draw_commands(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.7))
    p.drawRoundedRect(QRectF(3.5, 4.5, 17.0, 15.0), 2.5, 2.5)
    p.setPen(_pen(acc, 1.9))
    p.drawLine(QPointF(7.5, 9.0), QPointF(11.0, 12.0))
    p.drawLine(QPointF(11.0, 12.0), QPointF(7.5, 15.0))
    p.setPen(_pen(fg, 1.8))
    p.drawLine(QPointF(12.5, 15.0), QPointF(16.5, 15.0))


def _draw_theme_mode(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.7))
    p.drawEllipse(QRectF(4.5, 4.5, 15.0, 15.0))
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(acc)
    path = QPainterPath()
    path.moveTo(12.0, 4.5)
    path.arcTo(QRectF(4.5, 4.5, 15.0, 15.0), 90.0, 180.0)
    path.closeSubpath()
    p.drawPath(path)


def _draw_collapse_up(p: QPainter, fg: QColor, _acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 2.0))
    p.drawLine(QPointF(6.5, 14.5), QPointF(12.0, 9.0))
    p.drawLine(QPointF(12.0, 9.0), QPointF(17.5, 14.5))


def _draw_collapse_down(p: QPainter, fg: QColor, _acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 2.0))
    p.drawLine(QPointF(6.5, 9.5), QPointF(12.0, 15.0))
    p.drawLine(QPointF(12.0, 15.0), QPointF(17.5, 9.5))


def _draw_clear_format(p: QPainter, fg: QColor, _acc: QColor, _m: QColor, _ok: QColor, danger: QColor) -> None:
    # Capital A on left + angled eraser on bottom right (Word-style Clear Formatting)
    p.setPen(_pen(fg, 1.8))
    p.drawLine(QPointF(3.5, 15.5), QPointF(8.2, 4.0))
    p.drawLine(QPointF(8.2, 4.0), QPointF(12.8, 15.5))
    p.drawLine(QPointF(5.2, 11.5), QPointF(11.2, 11.5))

    p.setPen(_pen(danger, 1.6))
    p.setBrush(QColor(danger.red(), danger.green(), danger.blue(), 75))
    eraser = QPolygonF([
        QPointF(12.0, 16.5),
        QPointF(16.8, 11.2),
        QPointF(20.6, 14.4),
        QPointF(16.2, 19.6),
        QPointF(12.2, 19.6),
    ])
    p.drawPolygon(eraser)
    p.drawLine(QPointF(11.5, 19.8), QPointF(18.5, 19.8))


def _draw_bullet_list(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(acc)
    for y in (6.5, 12.0, 17.5):
        p.drawEllipse(QPointF(5.2, y), 1.6, 1.6)
    p.setPen(_pen(fg, 1.8))
    for y in (6.5, 12.0, 17.5):
        p.drawLine(QPointF(9.5, y), QPointF(19.5, y))


def _draw_ordered_list(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(acc)
    font = QFont("Segoe UI")
    font.setPixelSize(7)
    font.setBold(True)
    p.setFont(font)
    p.drawText(QRectF(2.0, 2.0, 6.5, 7.0), Qt.AlignmentFlag.AlignCenter, "1")
    p.drawText(QRectF(2.0, 8.5, 6.5, 7.0), Qt.AlignmentFlag.AlignCenter, "2")
    p.drawText(QRectF(2.0, 15.0, 6.5, 7.0), Qt.AlignmentFlag.AlignCenter, "3")
    p.setPen(_pen(fg, 1.8))
    for y in (5.8, 12.0, 18.2):
        p.drawLine(QPointF(10.0, y), QPointF(20.0, y))


def _draw_task_list(p: QPainter, fg: QColor, _acc: QColor, _m: QColor, ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(ok, 1.6))
    p.drawRoundedRect(QRectF(3.5, 4.5, 5.5, 5.5), 1.0, 1.0)
    p.drawLine(QPointF(4.8, 7.4), QPointF(6.0, 8.6))
    p.drawLine(QPointF(6.0, 8.6), QPointF(8.0, 6.0))
    p.setPen(_pen(fg, 1.6))
    p.drawRoundedRect(QRectF(3.5, 13.5, 5.5, 5.5), 1.0, 1.0)
    p.setPen(_pen(fg, 1.8))
    p.drawLine(QPointF(11.5, 7.2), QPointF(20.0, 7.2))
    p.drawLine(QPointF(11.5, 16.2), QPointF(20.0, 16.2))


def _draw_line_spacing(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(acc, 1.7))
    p.drawLine(QPointF(6.0, 5.0), QPointF(6.0, 19.0))
    p.drawLine(QPointF(3.8, 7.5), QPointF(6.0, 4.8))
    p.drawLine(QPointF(8.2, 7.5), QPointF(6.0, 4.8))
    p.drawLine(QPointF(3.8, 16.5), QPointF(6.0, 19.2))
    p.drawLine(QPointF(8.2, 16.5), QPointF(6.0, 19.2))
    p.setPen(_pen(fg, 1.8))
    for y in (6.5, 12.0, 17.5):
        p.drawLine(QPointF(11.0, y), QPointF(20.0, y))


def _draw_align_left(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    for idx, (y, x2) in enumerate(((5.5, 19.5), (9.8, 14.5), (14.1, 19.5), (18.4, 15.5))):
        p.setPen(_pen(acc if idx % 2 == 1 else fg, 1.85))
        p.drawLine(QPointF(4.0, y), QPointF(x2, y))


def _draw_align_center(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    for idx, (y, x1, x2) in enumerate(((5.5, 4.0, 20.0), (9.8, 6.8, 17.2), (14.1, 4.0, 20.0), (18.4, 6.5, 17.5))):
        p.setPen(_pen(acc if idx % 2 == 1 else fg, 1.85))
        p.drawLine(QPointF(x1, y), QPointF(x2, y))


def _draw_align_right(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    for idx, (y, x1) in enumerate(((5.5, 4.5), (9.8, 9.5), (14.1, 4.5), (18.4, 8.5))):
        p.setPen(_pen(acc if idx % 2 == 1 else fg, 1.85))
        p.drawLine(QPointF(x1, y), QPointF(20.0, y))


def _draw_align_justify(p: QPainter, fg: QColor, _acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.85))
    for y in (5.5, 9.8, 14.1, 18.4):
        p.drawLine(QPointF(4.0, y), QPointF(20.0, y))


def _draw_table(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 65))
    p.drawRect(QRectF(4.0, 4.5, 16.0, 4.5))
    p.setPen(_pen(fg, 1.6))
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawRoundedRect(QRectF(4.0, 4.5, 16.0, 15.0), 1.5, 1.5)
    p.drawLine(QPointF(4.0, 9.5), QPointF(20.0, 9.5))
    p.drawLine(QPointF(4.0, 14.5), QPointF(20.0, 14.5))
    p.drawLine(QPointF(9.5, 4.5), QPointF(9.5, 19.5))
    p.drawLine(QPointF(14.8, 4.5), QPointF(14.8, 19.5))


def _draw_table_tools(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawRect(QRectF(4.0, 5.0, 12.0, 12.0))
    p.drawLine(QPointF(4.0, 10.5), QPointF(16.0, 10.5))
    p.drawLine(QPointF(10.0, 5.0), QPointF(10.0, 17.0))
    p.setPen(_pen(acc, 2.0))
    p.drawLine(QPointF(18.0, 13.0), QPointF(18.0, 20.0))
    p.drawLine(QPointF(14.5, 16.5), QPointF(21.5, 16.5))


def _draw_table_style(p: QPainter, fg: QColor, acc: QColor, m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(acc)
    p.drawRect(QRectF(4.0, 4.5, 16.0, 4.2))
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 45))
    p.drawRect(QRectF(4.0, 12.3, 16.0, 3.6))
    p.setPen(_pen(m, 1.1))
    p.drawLine(QPointF(9.5, 8.7), QPointF(9.5, 19.5))
    p.drawLine(QPointF(14.8, 8.7), QPointF(14.8, 19.5))
    p.drawLine(QPointF(4.0, 12.3), QPointF(20.0, 12.3))
    p.drawLine(QPointF(4.0, 15.9), QPointF(20.0, 15.9))
    p.setPen(_pen(fg, 1.5))
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawRoundedRect(QRectF(4.0, 4.5, 16.0, 15.0), 1.5, 1.5)


def _draw_picture(p: QPainter, fg: QColor, acc: QColor, _m: QColor, ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.7))
    p.drawRoundedRect(QRectF(3.5, 4.5, 17.0, 15.0), 2.0, 2.0)
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(acc)
    p.drawEllipse(QPointF(8.2, 9.0), 1.8, 1.8)
    p.setPen(_pen(ok, 1.7))
    p.drawLine(QPointF(5.5, 17.0), QPointF(10.5, 12.5))
    p.drawLine(QPointF(10.5, 12.5), QPointF(13.5, 15.2))
    p.drawLine(QPointF(13.5, 15.2), QPointF(16.2, 11.2))
    p.drawLine(QPointF(16.2, 11.2), QPointF(19.0, 17.0))


def _draw_page_break(p: QPainter, fg: QColor, acc: QColor, m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawPolyline(QPolygonF([QPointF(5.5, 9.2), QPointF(5.5, 3.5), QPointF(18.5, 3.5), QPointF(18.5, 9.2)]))
    p.drawPolyline(QPolygonF([QPointF(5.5, 14.8), QPointF(5.5, 20.5), QPointF(18.5, 20.5), QPointF(18.5, 14.8)]))
    p.setPen(_pen(m, 1.2))
    p.drawLine(QPointF(8.0, 6.5), QPointF(16.0, 6.5))
    p.drawLine(QPointF(8.0, 17.6), QPointF(16.0, 17.6))
    dash_pen = QPen(acc, 1.9, Qt.PenStyle.DashLine, Qt.PenCapStyle.RoundCap)
    p.setPen(dash_pen)
    p.drawLine(QPointF(3.0, 12.0), QPointF(21.0, 12.0))


def _draw_section_break(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    # Portrait sheet above, dashed section divider, Landscape sheet below
    p.setPen(_pen(fg, 1.55))
    p.drawRoundedRect(QRectF(7.0, 3.0, 10.0, 6.5), 1.2, 1.2)
    p.setPen(_pen(acc, 1.65))
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 35))
    p.drawRoundedRect(QRectF(3.8, 14.5, 16.4, 6.5), 1.2, 1.2)
    p.setBrush(Qt.BrushStyle.NoBrush)
    dash_pen = QPen(acc, 1.85, Qt.PenStyle.DashLine, Qt.PenCapStyle.RoundCap)
    p.setPen(dash_pen)
    p.drawLine(QPointF(3.0, 12.0), QPointF(21.0, 12.0))


def _draw_horizontal_rule(p: QPainter, fg: QColor, acc: QColor, m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(m, 1.5))
    p.drawLine(QPointF(5.5, 7.0), QPointF(18.5, 7.0))
    p.drawLine(QPointF(5.5, 17.0), QPointF(18.5, 17.0))
    p.setPen(_pen(acc, 2.2))
    p.drawLine(QPointF(3.5, 12.0), QPointF(20.5, 12.0))


def _draw_hyperlink(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(acc, 1.9))
    p.drawRoundedRect(QRectF(3.5, 8.5, 8.5, 6.5), 3.2, 3.2)
    p.setPen(_pen(fg, 1.9))
    p.drawRoundedRect(QRectF(12.0, 8.5, 8.5, 6.5), 3.2, 3.2)
    p.setPen(_pen(acc, 2.0))
    p.drawLine(QPointF(9.5, 11.8), QPointF(14.5, 11.8))


def _draw_equation(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(acc, 1.9))
    path = QPainterPath()
    path.moveTo(18.0, 6.5)
    path.lineTo(18.0, 5.0)
    path.lineTo(6.5, 5.0)
    path.lineTo(12.8, 12.0)
    path.lineTo(6.5, 19.0)
    path.lineTo(18.0, 19.0)
    path.lineTo(18.0, 17.5)
    p.drawPath(path)


def _draw_caption(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawRoundedRect(QRectF(4.5, 3.5, 15.0, 11.0), 1.5, 1.5)
    p.setPen(_pen(acc, 2.0))
    p.drawLine(QPointF(5.5, 18.0), QPointF(18.5, 18.0))
    p.setPen(_pen(fg, 1.6))
    p.drawLine(QPointF(7.5, 20.5), QPointF(16.5, 20.5))


def _draw_cross_ref(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawRoundedRect(QRectF(4.0, 6.0, 11.5, 13.5), 1.5, 1.5)
    p.setPen(_pen(acc, 2.0))
    p.drawLine(QPointF(11.0, 13.0), QPointF(19.5, 4.5))
    p.drawLine(QPointF(14.5, 4.5), QPointF(19.5, 4.5))
    p.drawLine(QPointF(19.5, 4.5), QPointF(19.5, 9.5))


def _draw_header_footer(p: QPainter, fg: QColor, acc: QColor, m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawRoundedRect(QRectF(5.0, 3.0, 14.0, 18.0), 1.6, 1.6)
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(acc)
    p.drawRect(QRectF(6.8, 4.8, 10.4, 2.5))
    p.drawRect(QRectF(6.8, 16.7, 10.4, 2.5))
    p.setPen(_pen(m, 1.15))
    p.drawLine(QPointF(7.2, 10.0), QPointF(16.8, 10.0))
    p.drawLine(QPointF(7.2, 12.2), QPointF(16.8, 12.2))
    p.drawLine(QPointF(7.2, 14.4), QPointF(13.8, 14.4))


def _draw_print_layout(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 35))
    p.drawRoundedRect(QRectF(5.5, 3.5, 13.0, 17.0), 1.5, 1.5)
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.setPen(_pen(fg, 1.4))
    p.drawLine(QPointF(8.2, 8.0), QPointF(15.8, 8.0))
    p.drawLine(QPointF(8.2, 11.5), QPointF(15.8, 11.5))
    p.drawLine(QPointF(8.2, 15.0), QPointF(13.5, 15.0))


def _draw_ruler(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 35))
    p.drawRoundedRect(QRectF(3.5, 7.5, 17.0, 9.0), 1.5, 1.5)
    p.setPen(_pen(acc, 1.5))
    for x, h in ((6.5, 4.5), (9.2, 3.0), (12.0, 5.0), (14.8, 3.0), (17.5, 4.5)):
        p.drawLine(QPointF(x, 7.5), QPointF(x, 7.5 + h))


def _draw_navigator(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawRoundedRect(QRectF(3.5, 4.5, 17.0, 15.0), 2.0, 2.0)
    p.drawLine(QPointF(9.5, 4.5), QPointF(9.5, 19.5))
    p.setPen(_pen(acc, 1.6))
    p.drawLine(QPointF(5.2, 8.5), QPointF(8.0, 8.5))
    p.drawLine(QPointF(5.2, 12.0), QPointF(8.0, 12.0))
    p.drawLine(QPointF(5.2, 15.5), QPointF(8.0, 15.5))


def _draw_source_split(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawRoundedRect(QRectF(3.5, 4.5, 17.0, 15.0), 2.0, 2.0)
    p.drawLine(QPointF(12.0, 4.5), QPointF(12.0, 19.5))
    p.setPen(_pen(acc, 1.6))
    p.drawLine(QPointF(6.8, 10.0), QPointF(5.2, 12.0))
    p.drawLine(QPointF(5.2, 12.0), QPointF(6.8, 14.0))
    p.drawLine(QPointF(8.8, 10.0), QPointF(10.2, 12.0))
    p.drawLine(QPointF(10.2, 12.0), QPointF(8.8, 14.0))


def _draw_zoom_out(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.8))
    p.drawEllipse(QRectF(4.0, 4.0, 11.5, 11.5))
    p.drawLine(QPointF(13.8, 13.8), QPointF(19.5, 19.5))
    p.setPen(_pen(acc, 1.8))
    p.drawLine(QPointF(7.2, 9.8), QPointF(12.4, 9.8))


def _draw_zoom_in(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.8))
    p.drawEllipse(QRectF(4.0, 4.0, 11.5, 11.5))
    p.drawLine(QPointF(13.8, 13.8), QPointF(19.5, 19.5))
    p.setPen(_pen(acc, 1.8))
    p.drawLine(QPointF(7.2, 9.8), QPointF(12.4, 9.8))
    p.drawLine(QPointF(9.8, 7.2), QPointF(9.8, 12.4))


def _draw_spellcheck(p: QPainter, fg: QColor, _acc: QColor, _m: QColor, ok: QColor, _d: QColor) -> None:
    p.setPen(fg)
    font = QFont("Segoe UI")
    font.setPixelSize(8)
    font.setBold(True)
    p.setFont(font)
    p.drawText(QRectF(1.5, 1.5, 21.0, 10.0), Qt.AlignmentFlag.AlignCenter, "ABC")
    p.setPen(_pen(ok, 2.2))
    p.drawLine(QPointF(6.5, 16.5), QPointF(10.2, 20.0))
    p.drawLine(QPointF(10.2, 20.0), QPointF(17.5, 13.0))


def _draw_track_changes(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, danger: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawRoundedRect(QRectF(4.5, 3.5, 15.0, 17.0), 1.6, 1.6)
    p.setPen(_pen(danger, 1.7))
    p.drawLine(QPointF(7.5, 8.2), QPointF(16.5, 8.2))
    p.setPen(_pen(acc, 1.9))
    p.drawLine(QPointF(7.5, 12.5), QPointF(15.5, 12.5))
    p.setPen(_pen(fg, 1.5))
    p.drawLine(QPointF(7.5, 16.5), QPointF(13.5, 16.5))


def _draw_accept(p: QPainter, _fg: QColor, _acc: QColor, _m: QColor, ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(ok, 2.3))
    p.drawLine(QPointF(5.0, 12.5), QPointF(10.0, 17.5))
    p.drawLine(QPointF(10.0, 17.5), QPointF(19.0, 6.8))


def _draw_reject(p: QPainter, _fg: QColor, _acc: QColor, _m: QColor, _ok: QColor, danger: QColor) -> None:
    p.setPen(_pen(danger, 2.2))
    p.drawLine(QPointF(6.2, 6.2), QPointF(17.8, 17.8))
    p.drawLine(QPointF(17.8, 6.2), QPointF(6.2, 17.8))


def _draw_accept_all(p: QPainter, _fg: QColor, _acc: QColor, _m: QColor, ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(ok, 2.0))
    p.drawLine(QPointF(3.5, 12.5), QPointF(7.8, 17.0))
    p.drawLine(QPointF(7.8, 17.0), QPointF(15.2, 7.0))
    p.drawLine(QPointF(10.5, 14.5), QPointF(13.5, 17.2))
    p.drawLine(QPointF(13.5, 17.2), QPointF(20.5, 7.2))


def _draw_reject_all(p: QPainter, _fg: QColor, _acc: QColor, _m: QColor, _ok: QColor, danger: QColor) -> None:
    # Double X matching Accept All's double checkmark
    p.setPen(_pen(danger, 2.0))
    p.drawLine(QPointF(4.0, 6.8), QPointF(12.2, 15.2))
    p.drawLine(QPointF(12.2, 6.8), QPointF(4.0, 15.2))
    p.drawLine(QPointF(11.8, 9.2), QPointF(20.0, 17.6))
    p.drawLine(QPointF(20.0, 9.2), QPointF(11.8, 17.6))


def _draw_comment_add(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.65))
    path = QPainterPath()
    path.moveTo(4.0, 5.0)
    path.lineTo(20.0, 5.0)
    path.lineTo(20.0, 16.0)
    path.lineTo(10.5, 16.0)
    path.lineTo(6.5, 19.8)
    path.lineTo(6.5, 16.0)
    path.lineTo(4.0, 16.0)
    path.closeSubpath()
    p.drawPath(path)
    p.setPen(_pen(acc, 1.9))
    p.drawLine(QPointF(12.0, 7.8), QPointF(12.0, 13.2))
    p.drawLine(QPointF(9.3, 10.5), QPointF(14.7, 10.5))


def _draw_comments_panel(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawRoundedRect(QRectF(3.5, 4.5, 13.5, 10.0), 2.0, 2.0)
    p.setPen(_pen(acc, 1.6))
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 40))
    p.drawRoundedRect(QRectF(7.5, 10.0, 13.0, 9.5), 2.0, 2.0)


def _draw_comment_prev(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawRoundedRect(QRectF(4.0, 4.5, 16.0, 13.0), 2.0, 2.0)
    p.setPen(_pen(acc, 2.0))
    p.drawLine(QPointF(14.0, 7.5), QPointF(9.5, 11.0))
    p.drawLine(QPointF(9.5, 11.0), QPointF(14.0, 14.5))


def _draw_comment_next(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawRoundedRect(QRectF(4.0, 4.5, 16.0, 13.0), 2.0, 2.0)
    p.setPen(_pen(acc, 2.0))
    p.drawLine(QPointF(10.0, 7.5), QPointF(14.5, 11.0))
    p.drawLine(QPointF(14.5, 11.0), QPointF(10.0, 14.5))


def _draw_comment_delete(p: QPainter, fg: QColor, _acc: QColor, _m: QColor, _ok: QColor, danger: QColor) -> None:
    p.setPen(_pen(fg, 1.65))
    p.drawLine(QPointF(5.5, 7.0), QPointF(18.5, 7.0))
    p.drawRoundedRect(QRectF(9.2, 4.2, 5.6, 2.8), 1.0, 1.0)
    p.drawRoundedRect(QRectF(6.8, 7.0, 10.4, 13.0), 1.6, 1.6)
    p.setPen(_pen(danger, 1.6))
    p.drawLine(QPointF(10.0, 10.2), QPointF(10.0, 17.0))
    p.drawLine(QPointF(14.0, 10.2), QPointF(14.0, 17.0))


def _draw_ai_chat(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    # Rounded chat bubble with dual AI sparkle constellation
    p.setPen(_pen(fg, 1.65))
    path = QPainterPath()
    path.moveTo(3.5, 8.5)
    path.cubicTo(3.5, 6.0, 5.2, 5.0, 7.5, 5.0)
    path.lineTo(14.5, 5.0)
    path.moveTo(19.0, 10.5)
    path.lineTo(19.0, 13.8)
    path.cubicTo(19.0, 16.0, 17.5, 16.8, 15.2, 16.8)
    path.lineTo(9.5, 16.8)
    path.lineTo(5.8, 20.0)
    path.lineTo(6.2, 16.8)
    path.lineTo(5.5, 16.8)
    path.cubicTo(4.0, 16.8, 3.5, 15.5, 3.5, 13.8)
    path.closeSubpath()
    p.drawPath(path)

    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(acc)
    main_star = QPolygonF([
        QPointF(11.0, 7.2),
        QPointF(12.1, 9.9),
        QPointF(14.8, 11.0),
        QPointF(12.1, 12.1),
        QPointF(11.0, 14.8),
        QPointF(9.9, 12.1),
        QPointF(7.2, 11.0),
        QPointF(9.9, 9.9),
    ])
    p.drawPolygon(main_star)
    mini_star = QPolygonF([
        QPointF(18.2, 3.0),
        QPointF(18.9, 5.0),
        QPointF(21.0, 5.8),
        QPointF(18.9, 6.6),
        QPointF(18.2, 8.6),
        QPointF(17.5, 6.6),
        QPointF(15.4, 5.8),
        QPointF(17.5, 5.0),
    ])
    p.drawPolygon(mini_star)


def _draw_ai_rewrite(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.75))
    pen_poly = QPolygonF([
        QPointF(5.5, 18.5),
        QPointF(7.0, 14.0),
        QPointF(16.0, 5.0),
        QPointF(19.0, 8.0),
        QPointF(10.0, 17.0),
    ])
    p.drawPolygon(pen_poly)
    p.setPen(_pen(acc, 1.8))
    p.drawLine(QPointF(6.2, 7.5), QPointF(9.2, 7.5))
    p.drawLine(QPointF(7.7, 6.0), QPointF(7.7, 9.0))


def _draw_settings(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.65))
    p.drawEllipse(QRectF(5.5, 5.5, 13.0, 13.0))
    p.setPen(_pen(acc, 1.8))
    p.drawEllipse(QRectF(9.3, 9.3, 5.4, 5.4))
    p.setPen(_pen(fg, 1.9))
    for p1, p2 in (
        ((12.0, 3.0), (12.0, 5.5)),
        ((12.0, 18.5), (12.0, 21.0)),
        ((3.0, 12.0), (5.5, 12.0)),
        ((18.5, 12.0), (21.0, 12.0)),
        ((5.6, 5.6), (7.4, 7.4)),
        ((16.6, 16.6), (18.4, 18.4)),
        ((18.4, 5.6), (16.6, 7.4)),
        ((7.4, 16.6), (5.6, 18.4)),
    ):
        p.drawLine(QPointF(*p1), QPointF(*p2))


def _draw_read_aloud(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.7))
    p.setBrush(QColor(fg.red(), fg.green(), fg.blue(), 35))
    spk = QPolygonF([
        QPointF(4.0, 9.5),
        QPointF(8.0, 9.5),
        QPointF(12.5, 5.5),
        QPointF(12.5, 18.5),
        QPointF(8.0, 14.5),
        QPointF(4.0, 14.5),
    ])
    p.drawPolygon(spk)
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.setPen(_pen(acc, 1.85))
    arc1 = QPainterPath()
    arc1.arcMoveTo(QRectF(12.0, 8.0, 5.5, 8.0), -55)
    arc1.arcTo(QRectF(12.0, 8.0, 5.5, 8.0), -55, 110)
    p.drawPath(arc1)
    arc2 = QPainterPath()
    arc2.arcMoveTo(QRectF(13.5, 5.2, 7.5, 13.6), -55)
    arc2.arcTo(QRectF(13.5, 5.2, 7.5, 13.6), -55, 110)
    p.drawPath(arc2)


def _draw_read_doc(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawRoundedRect(QRectF(3.5, 4.0, 10.5, 16.0), 1.5, 1.5)
    p.drawLine(QPointF(6.0, 8.0), QPointF(11.5, 8.0))
    p.drawLine(QPointF(6.0, 11.8), QPointF(11.5, 11.8))
    p.drawLine(QPointF(6.0, 15.6), QPointF(9.8, 15.6))
    p.setPen(_pen(acc, 1.85))
    arc1 = QPainterPath()
    arc1.arcMoveTo(QRectF(13.5, 8.2, 4.6, 7.6), -55)
    arc1.arcTo(QRectF(13.5, 8.2, 4.6, 7.6), -55, 110)
    p.drawPath(arc1)
    arc2 = QPainterPath()
    arc2.arcMoveTo(QRectF(15.2, 5.5, 6.2, 13.0), -55)
    arc2.arcTo(QRectF(15.2, 5.5, 6.2, 13.0), -55, 110)
    p.drawPath(arc2)


def _draw_read_ai(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.drawRoundedRect(QRectF(3.2, 5.2, 11.2, 13.0), 2.2, 2.2)
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(acc)
    star = QPolygonF([
        QPointF(8.8, 7.4),
        QPointF(9.7, 10.4),
        QPointF(12.4, 11.5),
        QPointF(9.7, 12.6),
        QPointF(8.8, 15.6),
        QPointF(7.9, 12.6),
        QPointF(5.2, 11.5),
        QPointF(7.9, 10.4),
    ])
    p.drawPolygon(star)
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.setPen(_pen(acc, 1.85))
    arc1 = QPainterPath()
    arc1.arcMoveTo(QRectF(14.0, 8.2, 4.5, 7.6), -55)
    arc1.arcTo(QRectF(14.0, 8.2, 4.5, 7.6), -55, 110)
    p.drawPath(arc1)
    arc2 = QPainterPath()
    arc2.arcMoveTo(QRectF(15.6, 5.6, 5.8, 12.8), -55)
    arc2.arcTo(QRectF(15.6, 5.6, 5.8, 12.8), -55, 110)
    p.drawPath(arc2)


def _draw_stop(p: QPainter, fg: QColor, _acc: QColor, _m: QColor, _ok: QColor, danger: QColor) -> None:
    p.setPen(_pen(danger, 1.7))
    p.setBrush(QColor(danger.red(), danger.green(), danger.blue(), 200))
    p.drawRoundedRect(QRectF(5.5, 5.5, 13.0, 13.0), 2.2, 2.2)


# ---------------------------------------------------------------------- Spreadsheet Drawers (24x24 grid)


def _draw_cut(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.65))
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawEllipse(QRectF(4.0, 14.2, 4.8, 4.8))
    p.drawEllipse(QRectF(15.2, 14.2, 4.8, 4.8))
    p.drawLine(QPointF(8.2, 15.0), QPointF(16.8, 4.2))
    p.drawLine(QPointF(15.8, 15.0), QPointF(7.2, 4.2))
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(acc)
    p.drawEllipse(QRectF(10.8, 9.8, 2.4, 2.4))


def _draw_copy(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawRoundedRect(QRectF(4.5, 4.0, 10.5, 12.5), 1.6, 1.6)
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 35))
    p.drawRoundedRect(QRectF(9.0, 7.5, 10.5, 12.5), 1.6, 1.6)
    p.setPen(_pen(acc, 1.4))
    p.drawLine(QPointF(11.5, 11.5), QPointF(17.0, 11.5))
    p.drawLine(QPointF(11.5, 14.8), QPointF(17.0, 14.8))


def _draw_paste(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawRoundedRect(QRectF(5.0, 5.2, 14.0, 15.3), 1.8, 1.8)
    p.setPen(_pen(acc, 1.6))
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 45))
    p.drawRoundedRect(QRectF(8.5, 3.2, 7.0, 3.4), 1.2, 1.2)
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.setPen(_pen(fg, 1.4))
    p.drawLine(QPointF(8.2, 10.5), QPointF(15.8, 10.5))
    p.drawLine(QPointF(8.2, 13.8), QPointF(15.8, 13.8))
    p.drawLine(QPointF(8.2, 17.0), QPointF(13.2, 17.0))


def _draw_clear_cells(p: QPainter, fg: QColor, _acc: QColor, _m: QColor, _ok: QColor, danger: QColor) -> None:
    p.setPen(_pen(fg, 1.5))
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawRoundedRect(QRectF(3.8, 4.2, 14.2, 14.2), 1.6, 1.6)
    p.drawLine(QPointF(3.8, 9.0), QPointF(18.0, 9.0))
    p.drawLine(QPointF(10.8, 4.2), QPointF(10.8, 18.4))
    p.setPen(_pen(danger, 2.0))
    p.drawLine(QPointF(13.5, 13.5), QPointF(20.0, 20.0))
    p.drawLine(QPointF(20.0, 13.5), QPointF(13.5, 20.0))


def _draw_cell_fill(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.6))
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 55))
    bucket = QPolygonF([
        QPointF(5.0, 10.5),
        QPointF(11.5, 4.0),
        QPointF(16.8, 9.3),
        QPointF(10.3, 15.8),
    ])
    p.drawPolygon(bucket)
    p.drawLine(QPointF(9.0, 4.0), QPointF(11.5, 6.5))
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(acc)
    drop = QPainterPath()
    drop.moveTo(18.5, 11.2)
    drop.quadTo(20.6, 14.0, 18.5, 15.8)
    drop.quadTo(16.4, 14.0, 18.5, 11.2)
    p.drawPath(drop)
    p.drawRoundedRect(QRectF(3.5, 18.2, 17.0, 3.0), 1.0, 1.0)


def _draw_currency(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(fg)
    font = QFont("Segoe UI")
    font.setPixelSize(16)
    font.setBold(True)
    p.setFont(font)
    p.drawText(QRectF(3.0, 1.5, 18.0, 16.5), Qt.AlignmentFlag.AlignCenter, "$")
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(acc)
    p.drawRoundedRect(QRectF(5.5, 18.8, 13.0, 2.2), 1.0, 1.0)


def _draw_percent(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(acc, 1.9))
    p.drawLine(QPointF(18.0, 5.2), QPointF(6.0, 18.8))
    p.setPen(_pen(fg, 1.65))
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawEllipse(QRectF(4.8, 4.8, 5.4, 5.4))
    p.drawEllipse(QRectF(13.8, 13.8, 5.4, 5.4))


def _draw_decimals(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(fg)
    font = QFont("Segoe UI")
    font.setPixelSize(11)
    font.setBold(True)
    p.setFont(font)
    p.drawText(QRectF(1.5, 4.0, 21.0, 14.0), Qt.AlignmentFlag.AlignCenter, ".00")
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(acc)
    p.drawRoundedRect(QRectF(5.0, 18.2, 14.0, 2.0), 1.0, 1.0)


def _draw_dec_inc(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(fg)
    font = QFont("Segoe UI")
    font.setPixelSize(9)
    font.setBold(True)
    p.setFont(font)
    p.drawText(QRectF(2.0, 2.5, 20.0, 10.5), Qt.AlignmentFlag.AlignCenter, ".00")
    p.setPen(_pen(acc, 1.8))
    p.drawLine(QPointF(5.5, 16.8), QPointF(18.5, 16.8))
    p.drawLine(QPointF(15.0, 13.6), QPointF(18.5, 16.8))
    p.drawLine(QPointF(15.0, 20.0), QPointF(18.5, 16.8))


def _draw_dec_dec(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(fg)
    font = QFont("Segoe UI")
    font.setPixelSize(9)
    font.setBold(True)
    p.setFont(font)
    p.drawText(QRectF(2.0, 2.5, 20.0, 10.5), Qt.AlignmentFlag.AlignCenter, ".0")
    p.setPen(_pen(acc, 1.8))
    p.drawLine(QPointF(18.5, 16.8), QPointF(5.5, 16.8))
    p.drawLine(QPointF(9.0, 13.6), QPointF(5.5, 16.8))
    p.drawLine(QPointF(9.0, 20.0), QPointF(5.5, 16.8))


def _draw_row_add(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.5))
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 45))
    p.drawRoundedRect(QRectF(3.0, 6.5, 15.5, 6.0), 1.2, 1.2)
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawLine(QPointF(8.2, 6.5), QPointF(8.2, 12.5))
    p.drawLine(QPointF(13.2, 6.5), QPointF(13.2, 12.5))
    p.setPen(_pen(acc, 2.0))
    p.drawLine(QPointF(17.5, 13.8), QPointF(17.5, 20.2))
    p.drawLine(QPointF(14.3, 17.0), QPointF(20.7, 17.0))


def _draw_row_del(p: QPainter, fg: QColor, _acc: QColor, _m: QColor, _ok: QColor, danger: QColor) -> None:
    p.setPen(_pen(fg, 1.5))
    p.setBrush(QColor(danger.red(), danger.green(), danger.blue(), 35))
    p.drawRoundedRect(QRectF(3.0, 6.5, 15.5, 6.0), 1.2, 1.2)
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawLine(QPointF(8.2, 6.5), QPointF(8.2, 12.5))
    p.drawLine(QPointF(13.2, 6.5), QPointF(13.2, 12.5))
    p.setPen(_pen(danger, 2.0))
    p.drawLine(QPointF(14.8, 14.5), QPointF(20.2, 19.9))
    p.drawLine(QPointF(20.2, 14.5), QPointF(14.8, 19.9))


def _draw_col_add(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.5))
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 45))
    p.drawRoundedRect(QRectF(6.5, 3.0, 6.0, 15.5), 1.2, 1.2)
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawLine(QPointF(6.5, 8.2), QPointF(12.5, 8.2))
    p.drawLine(QPointF(6.5, 13.2), QPointF(12.5, 13.2))
    p.setPen(_pen(acc, 2.0))
    p.drawLine(QPointF(17.5, 13.8), QPointF(17.5, 20.2))
    p.drawLine(QPointF(14.3, 17.0), QPointF(20.7, 17.0))


def _draw_col_del(p: QPainter, fg: QColor, _acc: QColor, _m: QColor, _ok: QColor, danger: QColor) -> None:
    p.setPen(_pen(fg, 1.5))
    p.setBrush(QColor(danger.red(), danger.green(), danger.blue(), 35))
    p.drawRoundedRect(QRectF(6.5, 3.0, 6.0, 15.5), 1.2, 1.2)
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawLine(QPointF(6.5, 8.2), QPointF(12.5, 8.2))
    p.drawLine(QPointF(6.5, 13.2), QPointF(12.5, 13.2))
    p.setPen(_pen(danger, 2.0))
    p.drawLine(QPointF(14.8, 14.5), QPointF(20.2, 19.9))
    p.drawLine(QPointF(20.2, 14.5), QPointF(14.8, 19.9))


def _draw_sort_az(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    font = QFont("Segoe UI")
    font.setPixelSize(9)
    font.setBold(True)
    p.setFont(font)
    p.setPen(acc)
    p.drawText(QRectF(2.5, 2.5, 9.5, 9.5), Qt.AlignmentFlag.AlignCenter, "A")
    p.setPen(fg)
    p.drawText(QRectF(2.5, 12.0, 9.5, 9.5), Qt.AlignmentFlag.AlignCenter, "Z")
    p.setPen(_pen(fg, 1.8))
    p.drawLine(QPointF(16.5, 4.5), QPointF(16.5, 19.5))
    p.drawLine(QPointF(13.2, 16.0), QPointF(16.5, 19.5))
    p.drawLine(QPointF(19.8, 16.0), QPointF(16.5, 19.5))


def _draw_sort_za(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    font = QFont("Segoe UI")
    font.setPixelSize(9)
    font.setBold(True)
    p.setFont(font)
    p.setPen(acc)
    p.drawText(QRectF(2.5, 2.5, 9.5, 9.5), Qt.AlignmentFlag.AlignCenter, "Z")
    p.setPen(fg)
    p.drawText(QRectF(2.5, 12.0, 9.5, 9.5), Qt.AlignmentFlag.AlignCenter, "A")
    p.setPen(_pen(fg, 1.8))
    p.drawLine(QPointF(16.5, 4.5), QPointF(16.5, 19.5))
    p.drawLine(QPointF(13.2, 16.0), QPointF(16.5, 19.5))
    p.drawLine(QPointF(19.8, 16.0), QPointF(16.5, 19.5))


def _draw_formula_sum(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 2.0))
    sigma = QPainterPath()
    sigma.moveTo(17.5, 5.0)
    sigma.lineTo(6.5, 5.0)
    sigma.lineTo(13.0, 12.0)
    sigma.lineTo(6.5, 19.0)
    sigma.lineTo(17.5, 19.0)
    p.drawPath(sigma)
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(acc)
    p.drawRoundedRect(QRectF(16.0, 17.5, 3.0, 3.0), 0.8, 0.8)


def _draw_formula_fx(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    font = QFont("Segoe UI")
    font.setPixelSize(13)
    font.setBold(True)
    font.setItalic(True)
    p.setFont(font)
    p.setPen(fg)
    p.drawText(QRectF(2.0, 3.0, 13.0, 18.0), Qt.AlignmentFlag.AlignCenter, "f")
    p.setPen(acc)
    p.drawText(QRectF(9.5, 5.0, 12.0, 16.0), Qt.AlignmentFlag.AlignCenter, "x")


def _draw_freeze_row(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 85))
    p.drawRoundedRect(QRectF(3.5, 4.0, 17.0, 5.2), 1.5, 1.5)
    p.setPen(_pen(fg, 1.6))
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawRoundedRect(QRectF(3.5, 4.0, 17.0, 16.0), 2.0, 2.0)
    p.drawLine(QPointF(9.2, 4.0), QPointF(9.2, 20.0))
    p.drawLine(QPointF(14.8, 4.0), QPointF(14.8, 20.0))
    p.drawLine(QPointF(3.5, 14.5), QPointF(20.5, 14.5))
    p.setPen(_pen(acc, 2.0))
    p.drawLine(QPointF(3.0, 9.2), QPointF(21.0, 9.2))


def _draw_autofit(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.7))
    p.drawLine(QPointF(4.0, 4.0), QPointF(4.0, 20.0))
    p.drawLine(QPointF(20.0, 4.0), QPointF(20.0, 20.0))
    p.setPen(_pen(acc, 1.85))
    p.drawLine(QPointF(6.5, 12.0), QPointF(17.5, 12.0))
    p.drawLine(QPointF(9.5, 9.2), QPointF(6.5, 12.0))
    p.drawLine(QPointF(9.5, 14.8), QPointF(6.5, 12.0))
    p.drawLine(QPointF(14.5, 9.2), QPointF(17.5, 12.0))
    p.drawLine(QPointF(14.5, 14.8), QPointF(17.5, 12.0))


def _draw_md_table(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.55))
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawRoundedRect(QRectF(3.2, 4.0, 15.2, 13.0), 1.8, 1.8)
    p.drawLine(QPointF(3.2, 8.5), QPointF(18.4, 8.5))
    p.drawLine(QPointF(8.3, 4.0), QPointF(8.3, 17.0))
    p.drawLine(QPointF(13.4, 4.0), QPointF(13.4, 17.0))
    font = QFont("Segoe UI")
    font.setPixelSize(8)
    font.setBold(True)
    p.setFont(font)
    p.setPen(acc)
    p.drawText(QRectF(11.5, 12.0, 11.0, 10.5), Qt.AlignmentFlag.AlignCenter, "M")


def _draw_ai_cell_ref(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.5))
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawRoundedRect(QRectF(3.2, 4.2, 13.5, 12.5), 1.6, 1.6)
    p.drawLine(QPointF(3.2, 10.4), QPointF(16.7, 10.4))
    p.drawLine(QPointF(9.8, 4.2), QPointF(9.8, 16.7))
    p.setPen(_pen(acc, 1.6))
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 80))
    p.drawRect(QRectF(3.6, 4.6, 5.8, 5.4))
    p.setBrush(acc)
    p.drawRoundedRect(QRectF(12.2, 12.8, 8.8, 7.2), 2.0, 2.0)


def _draw_ai_populate(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.5))
    p.setBrush(Qt.BrushStyle.NoBrush)
    p.drawRoundedRect(QRectF(3.2, 4.5, 13.2, 13.5), 1.6, 1.6)
    p.drawLine(QPointF(3.2, 9.2), QPointF(16.4, 9.2))
    p.drawLine(QPointF(3.2, 13.8), QPointF(16.4, 13.8))
    p.drawLine(QPointF(9.8, 4.5), QPointF(9.8, 18.0))
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(acc)
    star = QPolygonF([
        QPointF(18.0, 8.2),
        QPointF(19.0, 12.0),
        QPointF(22.2, 13.2),
        QPointF(19.0, 14.4),
        QPointF(18.0, 18.2),
        QPointF(17.0, 14.4),
        QPointF(13.8, 13.2),
        QPointF(17.0, 12.0),
    ])
    p.drawPolygon(star)


def _draw_shapes(p: QPainter, fg: QColor, acc: QColor, _m: QColor, _ok: QColor, _d: QColor) -> None:
    p.setPen(_pen(fg, 1.7))
    p.setBrush(Qt.BrushStyle.NoBrush)
    # Horizontal line across top
    p.drawLine(QPointF(3.5, 5.2), QPointF(20.5, 5.2))
    # Rounded rectangle bottom-left
    p.drawRoundedRect(QRectF(3.5, 10.5, 9.2, 8.8), 1.6, 1.6)
    # Accent circle bottom-right
    p.setPen(_pen(acc, 1.7))
    p.setBrush(QColor(acc.red(), acc.green(), acc.blue(), 64))
    p.drawEllipse(QRectF(12.2, 9.8, 8.5, 8.5))


def _draw_chart(p, fg, acc, *_):
    p.setPen(_pen(fg))
    p.drawPolyline(QPolygonF([QPointF(3, 3), QPointF(3, 21), QPointF(21, 21)]))
    p.setPen(_pen(acc, 2.5))
    for x, y in [(8, 13), (13, 5), (18, 9)]:
        p.drawLine(x, y, x, 17)


def _draw_validate(p, fg, acc, *_):
    p.setPen(_pen(fg))
    p.drawRoundedRect(QRectF(3, 3, 18, 18), 4, 4)
    p.setPen(_pen(acc, 2.2))
    p.drawPolyline(QPolygonF([QPointF(7, 12), QPointF(11, 16), QPointF(17, 8)]))


def _draw_threshold(p, fg, acc, *_):
    p.setPen(_pen(fg))
    p.drawRoundedRect(QRectF(3, 3, 18, 18), 2, 2)
    p.drawLine(3, 9, 21, 9)
    p.drawLine(3, 15, 21, 15)
    p.fillRect(QRectF(5, 11, 14, 2), acc)


_DRAWERS: Dict[str, _DrawerFn] = {
    "chart": _draw_chart,
    "validate": _draw_validate,
    "threshold": _draw_threshold,
    "new_doc": _draw_new_doc,
    "new_sheet": _draw_new_sheet,
    "open_folder": _draw_open_folder,
    "save": _draw_save,
    "export_doc": _draw_export_doc,
    "undo": _draw_undo,
    "redo": _draw_redo,
    "find": _draw_find,
    "commands": _draw_commands,
    "theme_mode": _draw_theme_mode,
    "collapse_up": _draw_collapse_up,
    "collapse_down": _draw_collapse_down,
    "clear_format": _draw_clear_format,
    "bullet_list": _draw_bullet_list,
    "ordered_list": _draw_ordered_list,
    "task_list": _draw_task_list,
    "line_spacing": _draw_line_spacing,
    "align_left": _draw_align_left,
    "align_center": _draw_align_center,
    "align_right": _draw_align_right,
    "align_justify": _draw_align_justify,
    "table": _draw_table,
    "table_tools": _draw_table_tools,
    "table_style": _draw_table_style,
    "picture": _draw_picture,
    "shapes": _draw_shapes,
    "page_break": _draw_page_break,
    "section_break": _draw_section_break,
    "horizontal_rule": _draw_horizontal_rule,
    "hyperlink": _draw_hyperlink,
    "equation": _draw_equation,
    "caption": _draw_caption,
    "cross_ref": _draw_cross_ref,
    "header_footer": _draw_header_footer,
    "print_layout": _draw_print_layout,
    "ruler": _draw_ruler,
    "navigator": _draw_navigator,
    "source_split": _draw_source_split,
    "zoom_out": _draw_zoom_out,
    "zoom_in": _draw_zoom_in,
    "spellcheck": _draw_spellcheck,
    "track_changes": _draw_track_changes,
    "accept": _draw_accept,
    "reject": _draw_reject,
    "accept_all": _draw_accept_all,
    "reject_all": _draw_reject_all,
    "comment_add": _draw_comment_add,
    "comments_panel": _draw_comments_panel,
    "comment_prev": _draw_comment_prev,
    "comment_next": _draw_comment_next,
    "comment_delete": _draw_comment_delete,
    "ai_chat": _draw_ai_chat,
    "ai_rewrite": _draw_ai_rewrite,
    "settings": _draw_settings,
    "read_aloud": _draw_read_aloud,
    "read_doc": _draw_read_doc,
    "read_ai": _draw_read_ai,
    "stop": _draw_stop,
    "cut": _draw_cut,
    "copy": _draw_copy,
    "paste": _draw_paste,
    "clear_cells": _draw_clear_cells,
    "cell_fill": _draw_cell_fill,
    "currency": _draw_currency,
    "percent": _draw_percent,
    "decimals": _draw_decimals,
    "dec_inc": _draw_dec_inc,
    "dec_dec": _draw_dec_dec,
    "row_add": _draw_row_add,
    "row_del": _draw_row_del,
    "col_add": _draw_col_add,
    "col_del": _draw_col_del,
    "sort_az": _draw_sort_az,
    "sort_za": _draw_sort_za,
    "formula_sum": _draw_formula_sum,
    "formula_fx": _draw_formula_fx,
    "freeze_row": _draw_freeze_row,
    "autofit": _draw_autofit,
    "md_table": _draw_md_table,
    "ai_cell_ref": _draw_ai_cell_ref,
    "ai_populate": _draw_ai_populate,
}
