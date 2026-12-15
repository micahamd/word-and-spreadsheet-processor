"""Preview and print the same final PDF that the editor exports."""
from pathlib import Path
import tempfile

from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QSize
from PySide6.QtGui import QPageLayout, QPainter
from PySide6.QtPdf import QPdfDocument
from PySide6.QtPdfWidgets import QPdfView
from PySide6.QtPrintSupport import QPrintDialog, QPrinter
from PySide6.QtWidgets import (QDialog, QHBoxLayout, QLabel, QVBoxLayout, QPushButton,
                               QFileDialog, QMessageBox, QComboBox)
from core.safe_save import save_atomic


def print_pdf_file(parent, pdf_path: str, job_title: str = "Document") -> bool:
    """Send an existing PDF file to a physical/virtual printer via QPrintDialog."""
    try:
        pdf_bytes = Path(pdf_path).read_bytes()
    except OSError:
        return False
    doc = QPdfDocument(parent)
    pdf_buffer = QBuffer()
    try:
        pdf_buffer.setData(QByteArray(pdf_bytes))
        if not pdf_buffer.open(QIODevice.OpenModeFlag.ReadOnly):
            return False
        doc.load(pdf_buffer)
        if doc.error() != QPdfDocument.Error.None_ or doc.pageCount() <= 0:
            return False
        page_count = doc.pageCount()
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        printer.setDocName(job_title or "Document")

        dlg = QPrintDialog(printer, parent)
        dlg.setOption(QPrintDialog.PrintDialogOption.PrintPageRange, True)
        dlg.setMinMax(1, page_count)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return False

        if printer.printRange() == QPrinter.PrintRange.PageRange:
            start_page = max(1, min(page_count, printer.fromPage() or 1))
            end_page = max(1, min(page_count, printer.toPage() or page_count))
            if end_page < start_page:
                start_page, end_page = end_page, start_page
        else:
            start_page, end_page = 1, page_count

        painter = QPainter()
        started = False
        try:
            for idx in range(start_page - 1, end_page):
                pt = doc.pagePointSize(idx)
                orientation = (
                    QPageLayout.Orientation.Landscape
                    if pt.width() > pt.height()
                    else QPageLayout.Orientation.Portrait
                )
                printer.setPageOrientation(orientation)
                if not started:
                    if not painter.begin(printer):
                        return False
                    started = True
                else:
                    if not printer.newPage():
                        return False
                viewport = painter.viewport()
                img = doc.render(idx, QSize(viewport.width(), viewport.height()))
                if not img.isNull():
                    painter.drawImage(viewport, img)
        finally:
            if started:
                painter.end()
        return started
    finally:
        doc.close()
        if pdf_buffer.isOpen():
            pdf_buffer.close()


def preview(parent, tab):
    title = getattr(tab, "tab_title", None) or "Document"
    dialog = QDialog(parent)
    dialog.setWindowTitle(f"Print Preview — {title}")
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
    print_btn = QPushButton("Print…")
    print_btn.setEnabled(False)
    bar.addWidget(print_btn)
    close = QPushButton("Close")
    close.clicked.connect(dialog.reject)
    bar.addWidget(close)
    layout.addLayout(bar)
    view = QPdfView(dialog)
    view.setPageMode(QPdfView.PageMode.MultiPage)
    view.setZoomMode(QPdfView.ZoomMode.FitToWidth)
    layout.addWidget(view)
    pdf = QPdfDocument(dialog)
    pdf_buffer: QBuffer | None = None
    pdf_bytes: bytes | None = None
    temp = tempfile.TemporaryDirectory(prefix="np_preview_", ignore_cleanup_errors=True)
    path = Path(temp.name) / "preview.pdf"
    closed = False
    cleaned = False
    export_done = False

    def _cleanup_temp():
        nonlocal cleaned
        if cleaned:
            return
        cleaned = True
        try:
            temp.cleanup()
        except Exception:
            pass

    def change_zoom(index):
        if index < 2:
            view.setZoomMode((QPdfView.ZoomMode.FitToWidth, QPdfView.ZoomMode.FitInView)[index])
        else:
            view.setZoomMode(QPdfView.ZoomMode.Custom)
            view.setZoomFactor((1.0, 1.5, 2.0)[index-2])

    def save_pdf():
        file_path = getattr(tab, "file_path", None)
        hint = Path(file_path).with_suffix(".pdf") if file_path else Path(title + ".pdf")
        destination, _ = QFileDialog.getSaveFileName(dialog, "Save PDF", str(hint), "PDF (*.pdf)")
        if destination:
            if not destination.lower().endswith(".pdf"):
                destination += ".pdf"
            try:
                data = pdf_bytes if pdf_bytes is not None else path.read_bytes()
                save_atomic(destination, lambda out: Path(out).write_bytes(data), set())
            except OSError as exc:
                QMessageBox.warning(dialog, "Save failed", str(exc))

    def print_current():
        print_pdf_file(dialog, str(path), job_title=title)

    def finished(_, ok):
        nonlocal export_done, pdf_buffer, pdf_bytes
        export_done = True
        if closed:
            _cleanup_temp()
            return
        if not ok or not path.exists():
            status.setText("Preview failed. Check the document and page settings.")
            return
        try:
            pdf_bytes = path.read_bytes()
        except OSError:
            status.setText("Preview failed. Check the document and page settings.")
            return
        if pdf_buffer is not None and pdf_buffer.isOpen():
            pdf_buffer.close()
        pdf_buffer = QBuffer(dialog)
        pdf_buffer.setData(QByteArray(pdf_bytes))
        if not pdf_buffer.open(QIODevice.OpenModeFlag.ReadOnly):
            status.setText("Preview failed. Check the document and page settings.")
            return
        pdf.load(pdf_buffer)
        if pdf.error() != QPdfDocument.Error.None_ or not pdf.pageCount():
            status.setText("Preview failed. Check the document and page settings.")
            return
        view.setDocument(pdf)
        count = pdf.pageCount()
        status.setText(("1 page" if count == 1 else f"{count} pages") + " · Final text without review marks")
        save.setEnabled(True)
        print_btn.setEnabled(True)

    save.clicked.connect(save_pdf)
    print_btn.clicked.connect(print_current)
    zoom.currentIndexChanged.connect(change_zoom)
    try:
        try:
            if hasattr(tab, "sheet_count") and tab.sheet_count() > 1:
                tab.export_pdf(str(path), finished, all_sheets=True)
            else:
                tab.export_pdf(str(path), finished)
        except Exception as exc:
            export_done = True
            status.setText(f"Preview failed: {exc}")
        dialog.exec()
    finally:
        closed = True
        view.setDocument(None)
        pdf.close()
        if pdf_buffer is not None and pdf_buffer.isOpen():
            pdf_buffer.close()
        if export_done:
            _cleanup_temp()
        dialog.deleteLater()
