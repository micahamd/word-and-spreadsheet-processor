"""Selection-based analysis, numeric cell rules and Excel interchange."""
import math
from dataclasses import dataclass


def _parse_numeric_entry(raw):
    """Parse a numeric entry, allowing standard currency, comma, and percent formatting."""
    s = str(raw).strip()
    if not s or "_" in s:
        return None
    try:
        val = float(s)
        return val if math.isfinite(val) else None
    except ValueError:
        pass
    cleaned = s
    for sym in ("$", "€", "£", "¥", ","):
        cleaned = cleaned.replace(sym, "")
    cleaned = cleaned.strip()
    if not cleaned:
        return None
    is_pct = cleaned.endswith("%")
    if is_pct:
        cleaned = cleaned[:-1].strip()
        if not cleaned:
            return None
    try:
        val = float(cleaned)
        if is_pct:
            val /= 100.0
        return val if math.isfinite(val) else None
    except ValueError:
        return None


def invalid_entry(engine, updates):
    """Check the whole operation before accepting any edits."""
    from spreadsheet_tab import cell_to_ref
    for pos, raw in updates.items():
        limits = engine.cell_styles.get(pos, {}).get("number_range")
        if not limits or raw is None:
            continue
        s = str(raw).strip()
        if not s or raw == engine.raw_cells.get(pos) or s.startswith("="):
            continue
        low, high = limits
        val = _parse_numeric_entry(s)
        if val is not None and low <= val <= high:
            continue
        return f"{cell_to_ref(*pos)} requires a number from {low:g} to {high:g} or a blank."
    return ""


def write_rules(ws, styles, meta=None):
    from copy import deepcopy
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.utils.cell import get_column_letter
    grouped = {}
    for (r, c), st in styles.items():
        for key in ("number_range", "highlight_above"):
            if key in st:
                value = tuple(st[key]) if key == "number_range" else st[key]
                grouped.setdefault((key, value, c), []).append(r + 1)
    for (key, value, col), rows in grouped.items():
        letter = get_column_letter(col + 1)
        rows.sort()
        start = previous = rows[0]
        ranges = []
        for row in rows[1:] + [rows[-1] + 2]:
            if row > previous + 1:
                ranges.append(f"{letter}{start}:{letter}{previous}")
                start = row
            previous = row
        refs = " ".join(ranges)
        if key == "number_range":
            low, high = value
            rule = DataValidation(type="decimal", operator="between", formula1=str(low),
                                  formula2=str(high), allow_blank=True, showErrorMessage=True)
            rule.error = f"Enter a number from {low:g} to {high:g}."
            rule.sqref = refs
            ws.add_data_validation(rule)
        else:
            fill = PatternFill("solid", fgColor="FFFFE4A3")
            ws.conditional_formatting.add(refs, CellIsRule(operator="greaterThan",
                                                          formula=[str(value)], fill=fill))
    if meta:
        for dv in meta.get("other_data_validations", []) or []:
            ws.add_data_validation(deepcopy(dv))
        for sqref_str, rule in meta.get("other_conditional_formatting", []) or []:
            if sqref_str:
                ws.conditional_formatting.add(str(sqref_str), deepcopy(rule))


def read_rules(ws, styles, meta=None):
    from copy import deepcopy

    def apply(ranges, key, values):
        try:
            numbers = [float(x) for x in values]
        except (ValueError, TypeError):
            return False
        if not all(math.isfinite(x) for x in numbers):
            return False
        applied = False
        for region in ranges:
            if region.size["rows"] * region.size["columns"] > 100000:
                continue
            for r, c in region.cells:
                styles.setdefault((r - 1, c - 1), {})[key] = list(numbers) if len(numbers) == 2 else numbers[0]
                applied = True
        return applied

    dv_container = getattr(ws, "data_validations", None)
    for dv in (getattr(dv_container, "dataValidation", None) or []):
        ranges = getattr(getattr(dv, "sqref", None), "ranges", None) or []
        recognized = False
        if dv.type == "decimal" and dv.operator == "between" and dv.allow_blank and dv.showErrorMessage and ranges:
            recognized = apply(ranges, "number_range", [dv.formula1, dv.formula2])
        if not recognized and meta is not None:
            meta.setdefault("other_data_validations", []).append(deepcopy(dv))

    for group in (getattr(ws, "conditional_formatting", None) or []):
        sqref = getattr(group, "sqref", None)
        sqref_ranges = getattr(sqref, "ranges", None) or []
        sqref_str = str(sqref) if sqref is not None else ""
        for rule in ws.conditional_formatting[group]:
            dxf = getattr(rule, "dxf", None)
            fill = getattr(dxf, "fill", None) if dxf is not None else None
            fg = getattr(fill, "fgColor", None) if fill is not None else None
            fg_rgb = getattr(fg, "rgb", None) if fg is not None else None
            recognized = False
            if (rule.type == "cellIs" and rule.operator == "greaterThan"
                    and len(getattr(rule, "formula", None) or ()) == 1
                    and fg_rgb == "FFFFE4A3" and sqref_ranges):
                recognized = apply(sqref_ranges, "highlight_above", rule.formula)
            if not recognized and meta is not None:
                meta.setdefault("other_conditional_formatting", []).append((sqref_str, deepcopy(rule)))


@dataclass
class ChartData:
    labels: list
    series: list

    @classmethod
    def from_selection(cls, engine, bounds):
        (top, left), (bottom, right) = bounds
        if not (1 <= right - left <= 8 and 2 <= bottom - top <= 500):
            raise ValueError("Select a header row and 2–500 data rows. Use labels in the first column and 1–8 numeric series.")
        labels = [str(engine.get_value(r, left)) for r in range(top + 1, bottom + 1)]
        series = []
        for c in range(left + 1, right + 1):
            name = str(engine.get_value(top, c) or f"Series {c - left}")
            values = [engine.get_value(r, c) for r in range(top + 1, bottom + 1)]
            if any(type(v) not in (int, float) or not math.isfinite(v) for v in values):
                raise ValueError(f"Every data cell in {name} must contain a number.")
            series.append((name, values))
        return cls(labels, series)

    def export(self, path, title, kind):
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Chart data"
        for i, text in enumerate(["Category", *self.labels], 1):
            cell = ws.cell(i, 1, text)
            cell.data_type = "s"
        for col, (name, values) in enumerate(self.series, 2):
            ws.cell(1, col, name).data_type = "s"
            for row, value in enumerate(values, 2):
                ws.cell(row, col, value)
        add_chart(ws, {"kind": kind, "title": title, "bounds": ((0, 0), (ws.max_row - 1, ws.max_column - 1))})
        wb.save(path)


def add_chart(ws, spec, index=0):
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.utils.cell import get_column_letter
    (r, c), (bottom, right) = spec["bounds"]
    chart = LineChart() if spec["kind"] == "Line" else BarChart()
    if spec.get("title") is not None:
        chart.title = spec["title"]
    chart.add_data(Reference(ws, min_col=c + 2, max_col=right + 1, min_row=r + 1,
                             max_row=bottom + 1), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=c + 1, min_row=r + 2, max_row=bottom + 1))
    anchor = spec.get("anchor") or f"{get_column_letter(min(16384, right + 3))}{r + 2 + 17 * index}"
    ws.add_chart(chart, anchor)


def _cat_ref(cat):
    """Extract the category formula reference from either numRef or strRef."""
    if cat is None:
        return None
    for attr in ("numRef", "strRef"):
        ref_obj = getattr(cat, attr, None)
        formula = getattr(ref_obj, "f", None)
        if formula:
            return formula
    return None


def _extract_chart_title(title) -> str:
    """Safely extract chart title text across untitled, rich-text, and formula titles."""
    if title is None:
        return ""
    if isinstance(title, str):
        return title
    tx = getattr(title, "tx", None)
    if tx is None:
        return ""
    rich = getattr(tx, "rich", None)
    if rich is not None:
        paragraphs = []
        for p in (getattr(rich, "p", None) or []):
            runs = [getattr(r, "t", None) for r in (getattr(p, "r", None) or [])]
            text = "".join(t for t in runs if t is not None)
            if text:
                paragraphs.append(text)
        if paragraphs:
            return "\n".join(paragraphs)
    str_ref = getattr(tx, "strRef", None)
    if str_ref is not None:
        str_cache = getattr(str_ref, "strCache", None)
        pts = getattr(str_cache, "pt", None) or []
        if pts and getattr(pts[0], "v", None) is not None:
            return str(pts[0].v)
        if getattr(str_ref, "f", None):
            return str(str_ref.f)
    v = getattr(tx, "v", None)
    return str(v) if v is not None else ""


def read_charts(ws, meta):
    """Recognize adjacent local series. Preserve other native charts in XLSX copies."""
    from openpyxl.chart import BarChart, LineChart
    from openpyxl.utils.cell import get_column_letter, range_boundaries, quote_sheetname
    from copy import deepcopy
    prefix = quote_sheetname(ws.title) + "!"

    def ref(formula):
        if not isinstance(formula, str) or not formula.startswith(prefix):
            raise ValueError
        return range_boundaries(formula[len(prefix):])

    for chart in ws._charts:
        try:
            if not isinstance(chart, (BarChart, LineChart)) or not 1 <= len(chart.series) <= 8:
                raise ValueError
            if isinstance(chart, BarChart) and chart.type != "col":
                raise ValueError
            left, first, _, bottom = ref(_cat_ref(chart.series[0].cat))
            if first < 2 or not 1 <= bottom - first < 500:
                raise ValueError
            for offset, series in enumerate(chart.series, 1):
                col = left + offset
                if (ref(series.val.numRef.f) != (col, first, col, bottom)
                        or ref(series.tx.strRef.f) != (col, first - 1, col, first - 1)
                        or ref(_cat_ref(series.cat)) != (left, first, left, bottom)):
                    raise ValueError
            origin = chart.anchor._from
            meta.setdefault("charts", []).append({
                "title": _extract_chart_title(getattr(chart, "title", None)),
                "kind": "Column" if isinstance(chart, BarChart) else "Line",
                "bounds": [[first - 2, left - 1], [bottom - 1, left + len(chart.series) - 1]],
                "anchor": f"{get_column_letter(origin.col + 1)}{origin.row + 1}",
            })
        except (ValueError, TypeError, AttributeError, IndexError):
            meta.setdefault("other_charts", []).append(deepcopy(chart))
