"""Display a temporary Word-rendered snapshot without touching the document on disk."""
import os
from pathlib import Path
import subprocess
import tempfile

from PySide6.QtCore import QProcess, QTimer
from PySide6.QtPdf import QPdfDocument
from PySide6.QtPdfWidgets import QPdfView
from PySide6.QtWidgets import QDialog, QLabel, QVBoxLayout, QPushButton, QFileDialog, QMessageBox

from core.safe_save import save_atomic


def compile_helper(target):
    compiler = Path(os.environ["WINDIR"]) / "Microsoft.NET/Framework64/v4.0.30319/csc.exe"
    subprocess.run([compiler, "/nologo", "/target:exe", "/out:" + str(target),
                    Path(__file__).resolve().with_name("WordPreview.cs")],
                   creationflags=subprocess.CREATE_NO_WINDOW, check=True)


def preview(parent, write_snapshot):
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as directory:
        folder = Path(directory)
        preserved = write_snapshot(str(folder / "preview.docx"))
        helper = Path(__file__).resolve().with_name("WordPreview.exe")
        if not helper.exists():
            helper = folder / helper.name
            compile_helper(helper)
        dialog = QDialog(parent)
        dialog.setWindowTitle("Microsoft Word print preview")
        dialog.resize(950, 850)
        layout = QVBoxLayout(dialog)
        status = QLabel("Rendering the current document with Microsoft Word…")
        status.setWordWrap(True)
        layout.addWidget(status)
        view = QPdfView(dialog)
        view.setPageMode(QPdfView.PageMode.MultiPage)
        view.setZoomMode(QPdfView.ZoomMode.FitToWidth)
        layout.addWidget(view)
        pdf = QPdfDocument(dialog)
        save = QPushButton("Save PDF…")
        save.setEnabled(False)
        layout.addWidget(save)
        path = folder / "preview.pdf"

        def save_pdf():
            destination, _ = QFileDialog.getSaveFileName(dialog, "Save PDF", "Document.pdf", "PDF (*.pdf)")
            if destination:
                try:
                    save_atomic(destination, lambda out: Path(out).write_bytes(path.read_bytes()), set())
                except OSError as exc:
                    QMessageBox.warning(dialog, "Save failed", str(exc))

        def finished(code, _status):
            if code or pdf.load(str(path)) != QPdfDocument.Error.None_:
                error = bytes(process.readAllStandardError()).decode(errors="replace")
                status.setText("Word could not render the preview. " + error)
                return
            view.setDocument(pdf)
            detail = "Original Word package" if preserved else "Converted document"
            pages = "1 page" if pdf.pageCount() == 1 else f"{pdf.pageCount()} pages"
            status.setText(f"{detail} · {pages} · Print layout without review markup")
            save.setEnabled(True)

        process = QProcess(dialog)
        process.setWorkingDirectory(directory)
        process.finished.connect(finished)
        process.errorOccurred.connect(lambda _: status.setText(process.errorString()))
        save.clicked.connect(save_pdf)
        process.start(str(helper), [])
        QTimer.singleShot(90000, process, lambda: process.kill() if process.state() == QProcess.Running else None)
        dialog.exec()
        if process.state() != QProcess.NotRunning and not process.waitForFinished(1500):
            process.kill()
            process.waitForFinished(1500)
        pdf.close()
        dialog.deleteLater()
