"""Run with the packaged interpreter. No provider calls or personal files."""
import os
from pathlib import Path
import sys
import tempfile
import time

temp = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
home = Path(temp.name)
os.environ.update(USERPROFILE=str(home), HOME=str(home), QT_QPA_PLATFORM="offscreen",
                  QTWEBENGINE_CHROMIUM_FLAGS="--disable-gpu", HF_HUB_OFFLINE="1")
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from qt_app.main import QApplication, register_app_scheme, NoteProcessorWindow
from qt_app.recovery import Recovery
from PySide6.QtCore import QCoreApplication, QEvent, QTimer
from docx import Document
from openpyxl import load_workbook

errors = []
def capture_error(kind, value, tb):
    errors.append(value)
    sys.__excepthook__(kind, value, tb)


sys.excepthook = capture_error
register_app_scheme()
app = QApplication(["run_word_processor.py"])
app.setQuitOnLastWindowClosed(False)
w = NoteProcessorWindow(settings={}, headless=True)
w.show()


def wait_for(condition):
    end = time.monotonic() + 20
    while not condition() and time.monotonic() < end:
        app.processEvents()
        time.sleep(.01)
    assert condition(), "Editor timeout"


try:
    file = home / "demo.docx"
    doc = Document()
    doc.add_heading("Inventory", 1)
    doc.add_paragraph("Spare parts")
    doc.save(file)
    original = file.read_bytes()
    tab = w.open_file(str(file))
    wait_for(lambda: tab.is_ready)
    assert "Spare parts" in tab.get_markdown_sync()
    assert "Inventory" in w._provide_ai_context(query="inventory", limit=48000)[2]
    assert w.save_file() and file.read_bytes() == original
    rec = Recovery(w, home / "snapshots")
    tab.set_dirty(True)
    rec.capture(tab)
    path = rec.entries[tab][0]
    wait_for(path.exists)
    assert not rec.acquire(path)
    recovered = rec.restore(path)
    wait_for(lambda: recovered.is_ready)
    assert recovered.is_modified and not recovered.file_path
    assert "Spare parts" in recovered.get_markdown_sync()
    sheet = w.new_spreadsheet_tab()
    sheet.model.set_cells_batch({(0, 0): "42", (0, 1): "=A1+1"})
    assert "=A1+1" in w._provide_ai_context(query="B1")[2]
    class OfflineClient:
        def send_message_stream(self, messages, **kwargs):
            self.prompt = messages[-1]["content"]
            yield "Done"

    dock = w.ai_dock
    fake = OfflineClient()
    dock.llm_client = fake
    dock.include_doc_cb.setChecked(True)
    dock._extra_tabs_by_chat[dock._current_doc_key] = [str(file), str(file)]
    dock.refresh_open_tabs()
    print("Sending offline request", flush=True)
    dock._dispatch_message("Compare B1 with demo.docx")
    wait_for(lambda: not dock._active_jobs)
    assert fake.prompt.count("Spare parts") == 1 and fake.prompt.count("!B1:") == 1
    assert "Read-only reference" in fake.prompt and "Last input" in dock.last_request.text()
    rec.capture(sheet)
    clone = rec.restore(rec.entries[sheet][0])
    assert clone.is_modified() and not clone.file_path and clone.engine.get_value(0, 1) == 43
    book = home / "demo.xlsx"
    assert clone.save_file(str(book))
    assert load_workbook(book).active["B1"].value == "=A1+1"
    rec.close()
    assert not list((home / "snapshots").iterdir())
    print("PASS WebEngine, DOCX, workbook, AI context, recovery and XLSX", flush=True)
    if (Path(sys.prefix) / "pdf").exists():
        import anthropic, google.genai, openai, ollama, markitdown, sounddevice, soundfile
        import subprocess
        from reverb_tts import TTS, Voice
        import core.stt_engine, silero_vad, onnxruntime
        core.stt_engine._load_vendor_earlybird_class()
        core.stt_engine._StreamingVAD()
        from weasyprint import HTML
        import pymupdf
        pdf = HTML(string="<p>Test PDF</p>").write_pdf()
        with pymupdf.open(stream=pdf, filetype="pdf") as rendered:
            assert "Test PDF" in rendered[0].get_text()
        subprocess.run([str(Path(sys.prefix) / "ffmpeg.exe"), "-version"],
                       check=True, stdout=subprocess.DEVNULL)
        print("PASS offline provider SDKs, Reverb imports, WeasyPrint and FFmpeg", flush=True)
finally:
    w.close()
    w.deleteLater()
    QCoreApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete)
    QTimer.singleShot(150, app.quit)
    app.exec()
    assert not errors, errors
