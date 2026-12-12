"""Selection-based analysis, numeric cell rules and Excel interchange."""
import math
from dataclasses import dataclass


def invalid_entry(engine, updates):
    """Check the whole operation before accepting any edits."""
    from spreadsheet_tab import cell_to_ref
    for pos, raw in updates.items():
        limits = engine.cell_styles.get(pos, {}).get("number_range")
        if not limits or not raw or raw == engine.raw_cells.get(pos):
            continue
        low, high = limits
        try:
            if low <= float(raw) <= high and math.isfinite(float(raw)):
                continue
        except (TypeError, ValueError):
            pass
        return f"{cell_to_ref(*pos)} requires a number from {low:g} to {high:g} or a blank."
    return ""


def write_rules(ws, styles):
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


def read_rules(ws, styles):
    def apply(ranges, key, values):
        try:
            numbers = [float(x) for x in values]
        except (ValueError, TypeError):
            return
        if not all(math.isfinite(x) for x in numbers):
            return
        for region in ranges:
            if region.size["rows"] * region.size["columns"] > 100000:
                continue
            for r, c in region.cells:
                styles.setdefault((r - 1, c - 1), {})[key] = numbers if len(numbers) == 2 else numbers[0]

    for dv in ws.data_validations.dataValidation:
        if dv.type == "decimal" and dv.operator == "between" and dv.allow_blank and dv.showErrorMessage:
            apply(dv.sqref.ranges, "number_range", [dv.formula1, dv.formula2])
    for group in ws.conditional_formatting:
        for rule in ws.conditional_formatting[group]:
            if (rule.type == "cellIs" and rule.operator == "greaterThan" and len(rule.formula) == 1
                    and rule.dxf and rule.dxf.fill and rule.dxf.fill.fgColor.rgb == "FFFFE4A3"):
                apply(group.sqref.ranges, "highlight_above", rule.formula)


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
    chart.title = spec["title"]
    chart.add_data(Reference(ws, min_col=c + 2, max_col=right + 1, min_row=r + 1,
                             max_row=bottom + 1), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=c + 1, min_row=r + 2, max_row=bottom + 1))
    anchor = spec.get("anchor") or f"{get_column_letter(min(16384, right + 3))}{r + 2 + 17 * index}"
    ws.add_chart(chart, anchor)


def read_charts(ws, meta):
    """Recognize adjacent local series. Preserve other native charts in XLSX copies."""
    from openpyxl.chart import BarChart, LineChart
    from openpyxl.utils.cell import get_column_letter, range_boundaries, quote_sheetname
    from copy import deepcopy
    prefix = quote_sheetname(ws.title) + "!"

    def ref(formula):
        if not formula.startswith(prefix):
            raise ValueError
        return range_boundaries(formula[len(prefix):])

    for chart in ws._charts:
        try:
            if not isinstance(chart, (BarChart, LineChart)) or not 1 <= len(chart.series) <= 8:
                raise ValueError
            if isinstance(chart, BarChart) and chart.type != "col":
                raise ValueError
            left, first, _, bottom = ref(chart.series[0].cat.numRef.f)
            if first < 2 or not 1 <= bottom - first < 500:
                raise ValueError
            for offset, series in enumerate(chart.series, 1):
                col = left + offset
                if (ref(series.val.numRef.f) != (col, first, col, bottom)
                        or ref(series.tx.strRef.f) != (col, first - 1, col, first - 1)
                        or ref(series.cat.numRef.f) != (left, first, left, bottom)):
                    raise ValueError
            origin = chart.anchor._from
            meta.setdefault("charts", []).append({
                "title": chart.title.tx.rich.p[0].r[0].t,
                "kind": "Column" if isinstance(chart, BarChart) else "Line",
                "bounds": [[first - 2, left - 1], [bottom - 1, left + len(chart.series) - 1]],
                "anchor": f"{get_column_letter(origin.col + 1)}{origin.row + 1}",
            })
        except (ValueError, TypeError, AttributeError, IndexError):
            meta.setdefault("other_charts", []).append(deepcopy(chart))
