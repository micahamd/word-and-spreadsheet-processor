"""Dialogs for the spreadsheet analysis ribbon."""
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtGui import QPainter
from PySide6.QtWidgets import (QApplication, QComboBox, QDialog, QDialogButtonBox,
    QDoubleSpinBox, QFileDialog, QFormLayout, QHBoxLayout, QInputDialog, QLineEdit, QMessageBox,
    QPushButton, QVBoxLayout)

from core.safe_save import save_atomic
from core.sheet_tools import ChartData


def edit_rule(sheet, key):
    coords = sheet._selected_coords(5001)
    if len(coords) > 5000:
        QMessageBox.information(sheet, "Selection too large", "Select up to 5,000 cells at a time.")
        return
    validation = key == "number_range"
    dialog = QDialog(sheet)
    dialog.setWindowTitle("Data validation" if validation else "Conditional formatting")
    form = QFormLayout(dialog)
    existing = sheet.engine.cell_styles.get(coords[0], {}).get(key)
    defaults = (existing or [0, 100]) if validation else [existing or 0]
    fields = []
    for label, value in zip(["Minimum", "Maximum"] if validation else ["Highlight above"], defaults):
        field = QDoubleSpinBox()
        field.setRange(-1e12, 1e12)
        field.setDecimals(6)
        field.setValue(value)
        form.addRow(label, field)
        fields.append(field)
    buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    remove = buttons.addButton("Clear rule", QDialogButtonBox.DestructiveRole)
    remove.clicked.connect(lambda: dialog.done(2))
    buttons.accepted.connect(dialog.accept)
    buttons.rejected.connect(dialog.reject)
    form.addRow(buttons)
    while True:
        result = dialog.exec()
        if not result:
            return
        values = [field.value() for field in fields]
        if result == 1 and validation and values[0] > values[1]:
            QMessageBox.warning(sheet, "Invalid limits", "Minimum must be at most the maximum.")
            continue
        value = values if validation else values[0]
        sheet.model.apply_style_to_cells(coords, key, value if result == 1 else None)
        return


def show_chart(sheet):
    if sheet.table_view.selectionModel().selection().count() != 1:
        QMessageBox.information(sheet, "Chart", "Select one rectangular data range including headers.")
        return
    try:
        data = ChartData.from_selection(sheet.engine, sheet._selected_bounds())
    except ValueError as exc:
        QMessageBox.information(sheet, "Chart", str(exc))
        return
    ChartDialog(data, sheet, bounds=sheet._selected_bounds()).exec()


def saved_charts(sheet):
    charts = sheet.meta.get("charts", [])
    if not charts:
        QMessageBox.information(sheet, "Worksheet charts", "Use Chart on a selection, then choose Add to sheet.")
        return
    choices = [f"{i + 1}. {chart['title']}" for i, chart in enumerate(charts)]
    chosen, ok = QInputDialog.getItem(sheet, "Worksheet charts", "Chart", choices, 0, False)
    if not ok:
        return
    index = choices.index(chosen)
    spec = charts[index]
    try:
        data = ChartData.from_selection(sheet.engine, spec["bounds"])
    except ValueError as exc:
        if QMessageBox.question(sheet, "Invalid range", f"{exc} Remove this chart?",
                                QMessageBox.Yes | QMessageBox.Cancel, QMessageBox.Cancel) == QMessageBox.Yes:
            sheet.change_chart(index, None)
        return
    ChartDialog(data, sheet, spec["bounds"], index).exec()


class ChartDialog(QDialog):
    def __init__(self, data, parent=None, bounds=None, index=None):
        from PySide6.QtCharts import QChartView
        super().__init__(parent)
        self.data = data
        self.setWindowTitle("Chart from selection")
        self.resize(840, 540)
        layout = QVBoxLayout(self)
        controls = QHBoxLayout()
        self.title = QLineEdit("Chart")
        self.title.setAccessibleName("Chart title")
        self.kind = QComboBox()
        self.kind.addItems(["Column", "Line"])
        self.kind.setAccessibleName("Chart type")
        controls.addWidget(self.title, 1)
        controls.addWidget(self.kind)
        layout.addLayout(controls)
        self.view = QChartView()
        self.view.setRenderHint(QPainter.Antialiasing)
        layout.addWidget(self.view)
        buttons = QHBoxLayout()
        self.bounds, self.index = bounds, index
        if bounds is not None:
            apply = QPushButton("Add to sheet" if index is None else "Update")
            apply.clicked.connect(self.save_to_sheet)
            buttons.addWidget(apply)
        if index is not None:
            spec = parent.meta["charts"][index]
            self.title.setText(spec["title"])
            self.kind.setCurrentText(spec["kind"])
            remove = QPushButton("Remove")
            remove.clicked.connect(self.remove_chart)
            buttons.addWidget(remove)
        buttons.addStretch()
        for text, callback in [("Copy chart", self.copy_chart), ("Save PNG", lambda: self.save(".png")),
                               ("Export Excel chart", lambda: self.save(".xlsx")), ("Close", self.close)]:
            button = QPushButton(text)
            button.clicked.connect(callback)
            buttons.addWidget(button)
        layout.addLayout(buttons)
        self.kind.currentIndexChanged.connect(self.rebuild)
        self.title.textChanged.connect(self.update_title)
        self.rebuild()

    def save_to_sheet(self):
        sheet = self.parent()
        spec = {"bounds": self.bounds, "title": self.title.text().strip() or "Chart",
                "kind": self.kind.currentText()}
        sheet.change_chart(self.index, spec)
        self.accept()

    def remove_chart(self):
        if QMessageBox.question(self, "Remove chart", "Remove this chart from the worksheet?",
                                QMessageBox.Yes | QMessageBox.Cancel, QMessageBox.Cancel) == QMessageBox.Yes:
            self.parent().change_chart(self.index, None)
            self.accept()

    def update_title(self):
        from html import escape
        self.view.chart().setTitle(escape(self.title.text()))

    def rebuild(self):
        from PySide6.QtCharts import (QBarCategoryAxis, QBarSeries, QBarSet, QCategoryAxis,
                                      QChart, QLineSeries, QValueAxis)
        from html import escape
        chart = QChart()
        chart.legend().setAlignment(Qt.AlignBottom)
        labels = self.data.labels
        lines = self.kind.currentIndex() == 1
        bars = None if lines else QBarSeries()
        for name, values in self.data.series:
            if lines:
                series = QLineSeries()
                series.setName(escape(name))
                for i, v in enumerate(values):
                    series.append(i, v)
                chart.addSeries(series)
            else:
                group = QBarSet(escape(name))
                group.append(values)
                bars.append(group)
        if bars:
            chart.addSeries(bars)
        axis = QCategoryAxis() if lines else QBarCategoryAxis()
        # Category labels must be unique even when the source contains duplicates.
        seen = set()
        for i, label in enumerate(labels):
            text = escape(label) or str(i + 1)
            if len(labels) > 14 and i % ((len(labels) + 11) // 12):
                text = " "
            while text in seen:
                text += "\u200b"
            seen.add(text)
            if lines:
                if not i:
                    axis.setStartValue(-0.5)
                axis.append(text, i + 0.5)
            else:
                axis.append(text)
        if lines:
            axis.setRange(-0.5, len(labels) - 0.5)
        axis.setLabelsAngle(-35 if len(labels) > 6 else 0)
        vertical = QValueAxis()
        values = [v for _, points in self.data.series for v in points] + [0]
        vertical.setRange(min(values), max(values) if max(values) != min(values) else 1)
        vertical.applyNiceNumbers()
        chart.addAxis(axis, Qt.AlignBottom)
        chart.addAxis(vertical, Qt.AlignLeft)
        for series in chart.series():
            series.attachAxis(axis)
            series.attachAxis(vertical)
        old = self.view.chart()
        self.view.setChart(chart)
        old.deleteLater()
        self.update_title()

    def copy_chart(self):
        QApplication.clipboard().setPixmap(self.view.grab())

    def save(self, suffix):
        path, _ = QFileDialog.getSaveFileName(self, "Export chart", "Chart" + suffix,
                                               f"Chart (*{suffix})")
        if not path:
            return
        if not path.lower().endswith(suffix):
            path += suffix
        if self.parent() and self.parent().file_path and Path(path).resolve() == Path(self.parent().file_path).resolve():
            QMessageBox.warning(self, "Chart export", "Choose a different file from your source workbook.")
            return
        try:
            if suffix == ".png":
                save_atomic(path, lambda p: self.view.grab().save(p, "PNG"), set())
            else:
                save_atomic(path, lambda p: self.data.export(p, self.title.text(), self.kind.currentText()), set())
        except Exception as exc:
            QMessageBox.critical(self, "Chart export failed", str(exc))
