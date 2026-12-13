"""Preview the same final PDF that the editor exports."""
from pathlib import Path
import tempfile

from PySide6.QtPdf import QPdfDocument
from PySide6.QtPdfWidgets import QPdfView
from PySide6.QtWidgets import (QDialog, QHBoxLayout, QLabel, QVBoxLayout, QPushButton,
                               QFileDialog, QMessageBox, QComboBox)
from core.safe_save import save_atomic


def preview(parent, tab):
    dialog = QDialog(parent)
    dialog.setWindowTitle(f"Print Preview — {tab.tab_title}")
    dialog.resize(950, 850)
    layout = QVBoxLayout(dialog)
    bar = QHBoxLayout()
    status = QLabel("Preparing pages…")
    bar.addWidget(status, 1)
    zoom = QComboBox()
    zoom.addItems(["Fit width", "Fit page", "100%", "150%", "200%"])
    bar.addWidget(zoom)
    save = QPushButton("Save PDF…")
    save.setEnabled(False)
    bar.addWidget(save)
    close = QPushButton("Close")
    close.clicked.connect(dialog.reject)
    bar.addWidget(close)
    layout.addLayout(bar)
    view = QPdfView(dialog)
    view.setPageMode(QPdfView.PageMode.MultiPage)
    view.setZoomMode(QPdfView.ZoomMode.FitToWidth)
    layout.addWidget(view)
    pdf = QPdfDocument(dialog)
    temp = tempfile.TemporaryDirectory(prefix="np_preview_", ignore_cleanup_errors=True)
    path = Path(temp.name) / "preview.pdf"
    closed = False

    def change_zoom(index):
        if index < 2:
            view.setZoomMode((QPdfView.ZoomMode.FitToWidth, QPdfView.ZoomMode.FitInView)[index])
        else:
            view.setZoomMode(QPdfView.ZoomMode.Custom)
            view.setZoomFactor((1.0, 1.5, 2.0)[index-2])

    def save_pdf():
        hint = Path(tab.file_path).with_suffix(".pdf") if tab.file_path else Path((tab.tab_title or "Document") + ".pdf")
        destination, _ = QFileDialog.getSaveFileName(dialog, "Save PDF", str(hint), "PDF (*.pdf)")
        if destination:
            if not destination.lower().endswith(".pdf"):
                destination += ".pdf"
            try:
                save_atomic(destination, lambda out: Path(out).write_bytes(path.read_bytes()), set())
            except OSError as exc:
                QMessageBox.warning(dialog, "Save failed", str(exc))

    def finished(_, ok):
        if closed:
            temp.cleanup()
            return
        if not ok or pdf.load(str(path)) != QPdfDocument.Error.None_ or not pdf.pageCount():
            status.setText("Preview failed. Check the document and page settings.")
            return
        view.setDocument(pdf)
        count = pdf.pageCount()
        status.setText(("1 page" if count == 1 else f"{count} pages") + " · Final text without review marks")
        save.setEnabled(True)

    save.clicked.connect(save_pdf)
    zoom.currentIndexChanged.connect(change_zoom)
    try:
        tab.export_pdf(str(path), finished)
        dialog.exec()
    finally:
        closed = True
        pdf.close()
        if path.exists():
            temp.cleanup()
        dialog.deleteLater()
