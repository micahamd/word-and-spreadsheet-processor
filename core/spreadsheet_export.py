"""Export spreadsheets and multi-sheet workbooks to HTML and PDF."""

from __future__ import annotations

import base64
import html
import math
from pathlib import Path
import re
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

from PySide6.QtCore import QMarginsF, QSizeF
from PySide6.QtGui import QGuiApplication, QPageLayout, QPageSize, QTextDocument
from PySide6.QtPrintSupport import QPrinter

from core.safe_save import save_atomic
from core.sheet_tools import ChartData
from spreadsheet_tab import FormulaEngine, _normalize_hex_color


_DEFAULT_COL_WIDTH = 92
_CHART_PALETTE = (
    "#2563eb",
    "#dc2626",
    "#16a34a",
    "#d97706",
    "#7c3aed",
    "#0891b2",
    "#db2777",
    "#4f46e5",
)


def _format_cell_display(val: Any, style: Optional[Dict[str, Any]] = None) -> str:
    """Format an evaluated cell value according to ``FormulaEngine.cell_styles``."""
    if val is None or val == "":
        return ""
    st = style or {}
    fmt = st.get("format", "general")
    dec_places = st.get("decimal_places")

    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if fmt == "currency":
            dp = int(dec_places) if isinstance(dec_places, int) and dec_places >= 0 else 2
            if val < 0:
                return f"-${abs(val):,.{dp}f}"
            return f"${val:,.{dp}f}"
        if fmt == "percent":
            dp = int(dec_places) if isinstance(dec_places, int) and dec_places >= 0 else 1
            return f"{val * 100:.{dp}f}%"
        if fmt == "fixed2":
            return f"{val:,.2f}"
        if isinstance(dec_places, int) and dec_places >= 0:
            return f"{val:,.{dec_places}f}"
        if isinstance(val, float):
            if val.is_integer():
                return str(int(val))
            formatted = f"{val:.4f}".rstrip("0").rstrip(".")
            return "0" if formatted == "-0" else formatted
        return str(val)

    return str(val)


def _populated_bounds(ws) -> Tuple[int, int]:
    """Return ``(max_row, max_col)`` across ``raw_cells`` and ``cell_styles``, at least ``(0, 0)``."""
    max_r = 0
    max_c = 0
    for r, c in ws.engine.raw_cells:
        if r > max_r:
            max_r = r
        if c > max_c:
            max_c = c
    for r, c in ws.engine.cell_styles:
        if r > max_r:
            max_r = r
        if c > max_c:
            max_c = c
    return max_r, max_c


def _col_width_px(meta: Optional[Dict[str, Any]], col: int) -> int:
    col_widths = (meta or {}).get("col_widths") or {}
    raw = col_widths.get(col)
    if raw is None:
        raw = col_widths.get(str(col))
    try:
        val = int(raw)
        return val if val > 10 else _DEFAULT_COL_WIDTH
    except (TypeError, ValueError):
        return _DEFAULT_COL_WIDTH


def _render_chart_svg(
    chart: ChartData,
    width: int = 560,
    height: int = 240,
    *,
    kind: Optional[str] = None,
    title: Optional[str] = None,
) -> str:
    """Render a ``ChartData`` Column or Line chart as an inline SVG element."""
    categories = list(
        getattr(chart, "categories", None)
        or getattr(chart, "labels", None)
        or []
    )
    series = list(getattr(chart, "series", None) or [])
    chart_title = str(
        title if title is not None else getattr(chart, "title", "") or ""
    ).strip()
    chart_kind = str(
        kind if kind is not None else getattr(chart, "kind", "Column") or "Column"
    ).strip()
    is_line = chart_kind.lower() == "line"

    w = max(240, int(width))
    h = max(160, int(height))
    pad_left = 56.0
    pad_right = 20.0
    pad_top = 34.0 if chart_title else 18.0
    pad_bottom = 52.0 if len(series) > 0 else 36.0
    plot_w = max(80.0, w - pad_left - pad_right)
    plot_h = max(60.0, h - pad_top - pad_bottom)

    numeric_vals: List[float] = []
    for _name, values in series:
        for v in values:
            if isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(float(v)):
                numeric_vals.append(float(v))

    if numeric_vals:
        min_v = min(0.0, min(numeric_vals))
        max_v = max(0.0, max(numeric_vals))
    else:
        min_v, max_v = 0.0, 1.0
    if math.isclose(min_v, max_v):
        max_v = min_v + 1.0
    span = max_v - min_v

    def _y_for(val: float) -> float:
        return pad_top + plot_h - ((val - min_v) / span) * plot_h

    parts: List[str] = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" '
        f'viewBox="0 0 {w} {h}" style="max-width:100%;height:auto;'
        'background:#ffffff;border:1px solid #d4dce8;border-radius:4px;">'
    ]

    if chart_title:
        parts.append(
            f'<text x="{w / 2:.1f}" y="21" text-anchor="middle" '
            'font-family="Segoe UI,system-ui,sans-serif" font-size="13" '
            f'font-weight="600" fill="#1e293b">{html.escape(chart_title)}</text>'
        )

    # Horizontal gridlines and Y-axis ticks
    ticks = 4
    for i in range(ticks + 1):
        val = min_v + (span * i / ticks)
        y = _y_for(val)
        parts.append(
            f'<line x1="{pad_left:.1f}" y1="{y:.1f}" x2="{pad_left + plot_w:.1f}" y2="{y:.1f}" '
            'stroke="#e2e8f0" stroke-width="1"/>'
        )
        parts.append(
            f'<text x="{pad_left - 6:.1f}" y="{y + 3.5:.1f}" text-anchor="end" '
            'font-family="Segoe UI,system-ui,sans-serif" font-size="10" '
            f'fill="#475569">{html.escape(f"{val:.4g}")}</text>'
        )

    # Axes
    y_zero = _y_for(max(min_v, min(max_v, 0.0)))
    parts.append(
        f'<line x1="{pad_left:.1f}" y1="{pad_top:.1f}" x2="{pad_left:.1f}" '
        f'y2="{pad_top + plot_h:.1f}" stroke="#64748b" stroke-width="1.2"/>'
    )
    parts.append(
        f'<line x1="{pad_left:.1f}" y1="{y_zero:.1f}" x2="{pad_left + plot_w:.1f}" '
        f'y2="{y_zero:.1f}" stroke="#64748b" stroke-width="1.2"/>'
    )

    n_cats = max(len(categories), max((len(vals) for _, vals in series), default=0))
    n_series = len(series)

    if n_cats > 0 and n_series > 0:
        slot_w = plot_w / n_cats
        if is_line:
            for s_idx, (_name, values) in enumerate(series):
                color = _CHART_PALETTE[s_idx % len(_CHART_PALETTE)]
                pts: List[str] = []
                circles: List[str] = []
                for c_idx, raw_v in enumerate(values[:n_cats]):
                    if isinstance(raw_v, (int, float)) and not isinstance(raw_v, bool) and math.isfinite(float(raw_v)):
                        x = pad_left + (c_idx + 0.5) * slot_w
                        y = _y_for(float(raw_v))
                        pts.append(f"{x:.1f},{y:.1f}")
                        circles.append(
                            f'<circle cx="{x:.1f}" cy="{y:.1f}" r="3" fill="{color}"/>'
                        )
                if len(pts) >= 2:
                    parts.append(
                        f'<polyline fill="none" stroke="{color}" stroke-width="2" '
                        f'points="{" ".join(pts)}"/>'
                    )
                parts.extend(circles)
        else:
            group_w = slot_w * 0.72
            bar_w = max(2.0, group_w / max(1, n_series))
            for c_idx in range(n_cats):
                group_x0 = pad_left + c_idx * slot_w + (slot_w - group_w) / 2.0
                for s_idx, (_name, values) in enumerate(series):
                    if c_idx >= len(values):
                        continue
                    raw_v = values[c_idx]
                    if not (isinstance(raw_v, (int, float)) and not isinstance(raw_v, bool) and math.isfinite(float(raw_v))):
                        continue
                    color = _CHART_PALETTE[s_idx % len(_CHART_PALETTE)]
                    y_val = _y_for(float(raw_v))
                    bx = group_x0 + s_idx * bar_w
                    by = min(y_val, y_zero)
                    bh = max(1.0, abs(y_zero - y_val))
                    parts.append(
                        f'<rect x="{bx:.1f}" y="{by:.1f}" width="{max(1.0, bar_w - 1.0):.1f}" '
                        f'height="{bh:.1f}" fill="{color}"/>'
                    )

        # Category labels
        step = max(1, (n_cats + 11) // 12) if n_cats > 12 else 1
        label_y = pad_top + plot_h + 15.0
        for c_idx in range(0, n_cats, step):
            cat_text = str(categories[c_idx]) if c_idx < len(categories) else str(c_idx + 1)
            if len(cat_text) > 14:
                cat_text = cat_text[:13] + "…"
            cx = pad_left + (c_idx + 0.5) * slot_w
            parts.append(
                f'<text x="{cx:.1f}" y="{label_y:.1f}" text-anchor="middle" '
                'font-family="Segoe UI,system-ui,sans-serif" font-size="10" '
                f'fill="#334155">{html.escape(cat_text)}</text>'
            )

    # Legend
    if series:
        legend_y = h - 14.0
        est_item_w = max(72.0, plot_w / max(1, len(series)))
        start_x = pad_left
        for s_idx, (name, _vals) in enumerate(series):
            color = _CHART_PALETTE[s_idx % len(_CHART_PALETTE)]
            lx = start_x + s_idx * est_item_w
            if lx + 20 > w - 10:
                break
            label_str = str(name or f"Series {s_idx + 1}")
            if len(label_str) > 16:
                label_str = label_str[:15] + "…"
            parts.append(
                f'<rect x="{lx:.1f}" y="{legend_y - 8:.1f}" width="10" height="10" fill="{color}"/>'
            )
            parts.append(
                f'<text x="{lx + 14:.1f}" y="{legend_y + 1:.1f}" '
                'font-family="Segoe UI,system-ui,sans-serif" font-size="10" '
                f'fill="#1e293b">{html.escape(label_str)}</text>'
            )

    parts.append("</svg>")
    return "".join(parts)


def _cell_inline_css(
    val: Any,
    style: Optional[Dict[str, Any]],
    col_pct: float,
    gridlines: bool,
) -> str:
    css: List[str] = [
        f"width:{col_pct:.2f}%",
        "padding:4px 6px",
        "vertical-align:middle",
    ]
    if gridlines:
        css.append("border:1px solid #d4dce8")
    else:
        css.append("border:none")

    st = style or {}
    align = st.get("align")
    if align in ("left", "center", "right"):
        css.append(f"text-align:{align}")
    elif isinstance(val, (int, float)) and not isinstance(val, bool):
        css.append("text-align:right")
    else:
        css.append("text-align:left")

    # Background & conditional highlight
    bg_hex = None
    if "highlight_above" in st:
        if type(val) in (int, float) and val > st["highlight_above"]:
            bg_hex = "#ffe4a3"
    if bg_hex is None:
        bg_hex = _normalize_hex_color(st.get("bg"))
    if bg_hex:
        css.append(f"background-color:{bg_hex}")

    # Foreground & formula errors
    if isinstance(val, str) and val in FormulaEngine._ALL_ERRORS:
        css.append("color:#dc2626")
    else:
        fg_hex = _normalize_hex_color(st.get("fg"))
        if fg_hex:
            css.append(f"color:{fg_hex}")

    if st.get("bold"):
        css.append("font-weight:bold")
    if st.get("italic"):
        css.append("font-style:italic")
    if st.get("underline"):
        css.append("text-decoration:underline")
    if st.get("wrap"):
        css.append("white-space:pre-wrap")

    return ";".join(css)


def _select_sheets(sheets: Sequence[Any], active_idx: int, all_sheets: bool) -> List[Any]:
    seq = list(sheets)
    if not seq:
        return []
    if all_sheets:
        return seq
    idx = active_idx if 0 <= active_idx < len(seq) else 0
    return [seq[idx]]


def render_workbook_html(
    sheets: Sequence[Any],
    active_idx: int = 0,
    *,
    all_sheets: bool = False,
    title: str = "Spreadsheet",
    gridlines: bool = True,
) -> str:
    """Render one worksheet or an entire workbook to standalone HTML5/CSS."""
    selected = _select_sheets(sheets, active_idx, all_sheets)
    border_rule = "1px solid #d4dce8" if gridlines else "none"

    body_parts: List[str] = []
    for sheet_pos, ws in enumerate(selected):
        if all_sheets and sheet_pos > 0:
            body_parts.append('<div class="sheet-break"></div>')

        sheet_name = getattr(ws, "name", None) or f"Sheet{sheet_pos + 1}"
        body_parts.append(f'<h2 class="sheet-title">{html.escape(str(sheet_name))}</h2>')

        meta = getattr(ws, "meta", None) or {}
        engine = ws.engine
        max_r, max_c = _populated_bounds(ws)
        freeze_top = bool(
            meta.get("freeze_top_row", False)
            or int(meta.get("frozen_row", 0) or 0) > 0
        )

        widths = [_col_width_px(meta, c) for c in range(max_c + 1)]
        total_w = max(1, sum(widths))
        col_pcts = [(w / total_w) * 100.0 for w in widths]

        table_parts: List[str] = ['<table style="border-collapse:collapse;width:100%;">']
        table_parts.append(
            "<colgroup>"
            + "".join(f'<col style="width:{pct:.2f}%;"/>' for pct in col_pcts)
            + "</colgroup>"
        )

        def _render_row(r: int, tag: str) -> str:
            cells: List[str] = []
            for c in range(max_c + 1):
                val = engine.get_value(r, c)
                st = engine.cell_styles.get((r, c))
                disp = _format_cell_display(val, st)
                style_str = _cell_inline_css(val, st, col_pcts[c], gridlines)
                text_html = html.escape(disp) if disp != "" else "&nbsp;"
                cells.append(f'<{tag} style="{style_str}">{text_html}</{tag}>')
            return "<tr>" + "".join(cells) + "</tr>"

        if freeze_top:
            table_parts.append("<thead>")
            table_parts.append(_render_row(0, "th"))
            table_parts.append("</thead>")
            start_row = 1
        else:
            start_row = 0

        table_parts.append("<tbody>")
        for r in range(start_row, max_r + 1):
            table_parts.append(_render_row(r, "td"))
        table_parts.append("</tbody></table>")
        body_parts.append("".join(table_parts))

        charts = meta.get("charts") or []
        if charts:
            chart_blocks: List[str] = ['<div class="sheet-charts">']
            for spec in charts:
                if not isinstance(spec, dict) or "bounds" not in spec:
                    continue
                try:
                    cdata = ChartData.from_selection(engine, spec["bounds"])
                except ValueError:
                    continue
                svg = _render_chart_svg(
                    cdata,
                    kind=str(spec.get("kind") or "Column"),
                    title=str(spec.get("title") or "Chart"),
                )
                chart_blocks.append(f'<div class="chart-item">{svg}</div>')
            chart_blocks.append("</div>")
            body_parts.append("".join(chart_blocks))

    safe_title = html.escape(title or "Spreadsheet")
    return (
        "<!DOCTYPE html>\n"
        '<html lang="en">\n'
        "<head>\n"
        '<meta charset="utf-8"/>\n'
        f"<title>{safe_title}</title>\n"
        "<style>\n"
        "body { font-family: 'Segoe UI', system-ui, sans-serif; font-size: 10pt; color: #0f172a; margin: 18px; }\n"
        ".sheet-title { font-size: 13pt; margin: 12px 0 8px 0; color: #1e293b; }\n"
        f"table {{ border-collapse: collapse; width: 100%; border: {border_rule}; }}\n"
        f"th, td {{ border: {border_rule}; padding: 4px 6px; font-size: 9.5pt; }}\n"
        "thead th { background-color: #f1f5f9; font-weight: 600; }\n"
        ".sheet-charts { margin-top: 14px; }\n"
        ".chart-item { margin: 10px 0; }\n"
        ".sheet-break { break-before: page; page-break-before: always; }\n"
        "@media print { body { margin: 0; } }\n"
        "</style>\n"
        "</head>\n"
        "<body>\n"
        + "\n".join(body_parts)
        + "\n</body>\n</html>"
    )


def _inline_svgs_to_data_imgs(html_str: str) -> str:
    """Replace inline ``<svg>...</svg>`` blocks with ``<img src="data:image/svg+xml;base64,...">`` for QTextDocument."""
    def _repl(match: re.Match[str]) -> str:
        svg = match.group(0)
        b64 = base64.b64encode(svg.encode("utf-8")).decode("ascii")
        w_m = re.search(r'\bwidth="(\d+)"', svg)
        h_m = re.search(r'\bheight="(\d+)"', svg)
        dims = ""
        if w_m and h_m:
            dims = f' width="{w_m.group(1)}" height="{h_m.group(1)}"'
        return f'<img src="data:image/svg+xml;base64,{b64}"{dims}/>'

    return re.sub(r"<svg\b[^>]*>.*?</svg>", _repl, html_str, flags=re.DOTALL)


def export_spreadsheet_pdf(
    sheets: Sequence[Any],
    active_idx: int,
    out_path: str,
    *,
    all_sheets: bool = False,
    title: str = "Spreadsheet",
) -> Tuple[bool, str]:
    """Render selected sheet(s) to PDF via ``QTextDocument`` + ``QPrinter``."""
    if QGuiApplication.instance() is None:
        return False, "No Qt application instance is available for PDF export."

    selected = _select_sheets(sheets, active_idx, all_sheets)
    max_total_w = 0
    for ws in selected:
        _, max_c = _populated_bounds(ws)
        meta = getattr(ws, "meta", None) or {}
        total_w = sum(_col_width_px(meta, c) for c in range(max_c + 1))
        if total_w > max_total_w:
            max_total_w = total_w

    orientation = (
        QPageLayout.Orientation.Landscape
        if max_total_w > 680
        else QPageLayout.Orientation.Portrait
    )

    html_str = render_workbook_html(
        sheets,
        active_idx,
        all_sheets=all_sheets,
        title=title,
        gridlines=True,
    )
    pdf_html = _inline_svgs_to_data_imgs(html_str)

    try:
        target = Path(out_path)
        target.parent.mkdir(parents=True, exist_ok=True)

        def _write_staged(staged_path: str) -> bool:
            doc = QTextDocument()
            doc.setHtml(pdf_html)
            printer = QPrinter(QPrinter.PrinterMode.HighResolution)
            printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
            printer.setDocName(title or "Spreadsheet")
            layout = QPageLayout(
                QPageSize(QPageSize.PageSizeId.Letter),
                orientation,
                QMarginsF(0.5, 0.5, 0.5, 0.5),
                QPageLayout.Unit.Inch,
            )
            printer.setPageLayout(layout)
            printer.setOutputFileName(staged_path)
            doc.print_(printer)
            del printer
            del doc
            return Path(staged_path).exists() and Path(staged_path).stat().st_size > 0

        save_atomic(str(target), _write_staged, set())
        return True, str(target)
    except Exception as exc:
        return False, str(exc)


def export_spreadsheet_html(
    sheets: Sequence[Any],
    active_idx: int,
    out_path: str,
    *,
    all_sheets: bool = False,
    title: str = "Spreadsheet",
) -> None:
    """Write standalone HTML for selected sheet(s) atomically via ``save_atomic``."""
    html_str = render_workbook_html(
        sheets,
        active_idx,
        all_sheets=all_sheets,
        title=title,
        gridlines=True,
    )
    target = Path(out_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    save_atomic(
        str(target),
        lambda staged: Path(staged).write_text(html_str, encoding="utf-8"),
        set(),
    )
