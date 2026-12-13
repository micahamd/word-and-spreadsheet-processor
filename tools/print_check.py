"""Compare the preview, independently exported PDF and DOCX using synthetic pages."""
import os
from pathlib import Path
import sys
import tempfile
import time
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
temp = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
home = Path(temp.name)
os.environ.update(USERPROFILE=str(home), HOME=str(home), QT_QPA_PLATFORM="offscreen",
                  QTWEBENGINE_CHROMIUM_FLAGS="--disable-gpu")
from qt_app.main import QApplication, register_app_scheme, NoteProcessorWindow
from PySide6.QtCore import QCoreApplication, QEvent, QTimer
from PySide6.QtWidgets import QPushButton
from PySide6.QtPdfWidgets import QPdfView
from docx import Document
import pymupdf

register_app_scheme()
app = QApplication([])
app.setQuitOnLastWindowClosed(False)
w = NoteProcessorWindow(settings={}, headless=True)
w.show()


def wait_for(predicate):
    end = time.monotonic() + 55
    while not predicate() and time.monotonic() < end:
        app.processEvents()
        time.sleep(.01)
    assert predicate()


def paragraph(text):
    return {"type":"paragraph", "content":[{"type":"text", "text":text}]}


try:
    tab = w.new_document_tab()
    wait_for(lambda: tab.is_ready)
    first = paragraph("First page ")
    for kind, text in (("deletion","OLD"), ("insertion","NEW")):
        first["content"].append({"type":"text", "text":text, "marks":[
            {"type":kind, "attrs":{"changeId":kind, "author":"Sam"}}]})
    tab.load_payload({"doc":{"type":"doc","content":[first, {"type":"pageBreak"},
        paragraph("Second page"), {"type":"sectionBreak","attrs":{"orientation":"landscape","columns":2}},
        paragraph("Third page")]}, "page_setup":{"page_size":"Letter", "margin_left_in":1.25,
        "header_text":"Inventory", "footer_text":"Internal", "show_page_numbers":True}})
    tab.set_zoom(145)
    before = tab.get_payload_sync(strict=True)
    result = []
    tab.export_pdf(str(home/"direct.pdf"), lambda name,ok: result.append(ok))
    wait_for(lambda: result)
    assert result == [True]
    saved = home/"preview.pdf"
    page_count = []
    def check_dialog():
        dialog = app.activeModalWidget()
        if dialog:
            for button in dialog.findChildren(QPushButton):
                if button.text().startswith("Save PDF") and button.isEnabled():
                    page_count.append(dialog.findChild(QPdfView).document().pageCount())
                    button.click()
                    dialog.accept()
                    return
        QTimer.singleShot(60, check_dialog)
    QTimer.singleShot(60, check_dialog)
    QTimer.singleShot(55000, app.quit)
    with patch("qt_app.print_preview.QFileDialog.getSaveFileName", return_value=(str(saved),"")):
        w.print_preview()
    assert page_count == [3], page_count
    assert before == tab.get_payload_sync(strict=True)
    docx = home/"review.docx"
    w._serialize_word(tab, before, str(docx))
    if "--keep" in sys.argv:
        import shutil
        folder = Path(sys.argv[sys.argv.index("--keep")+1])
        folder.mkdir(parents=True, exist_ok=True)
        for item in (docx, saved):
            shutil.copyfile(item, folder / item.name)
    doc = Document(docx)
    assert doc.sections[0].header.paragraphs[0].text == "Inventory"
    assert doc.sections[0].footer.paragraphs[0].text.startswith("Internal")
    assert doc.styles["Normal"].font.size.pt == 11
    assert doc.styles["Heading 1"].font.size.pt == 20
    assert len(doc.sections) == 2 and doc.sections[1].page_width.inches == 11
    assert doc.sections[0].left_margin.inches == 1.25
    assert "w:delText" in doc._element.xml and "w:ins" in doc._element.xml
    with pymupdf.open(home/"direct.pdf") as direct, pymupdf.open(saved) as preview:
        assert len(direct) == len(preview) == 3
        for i, title in enumerate(["First page", "Second page", "Third page"]):
            page = preview[i]
            print(i, page.rect, repr(page.get_text()),page.search_for(title),flush=True)
            assert page.get_pixmap().samples == direct[i].get_pixmap().samples
            assert page.rect.width == (792 if i == 2 else 612)
            assert "Inventory" in page.get_text()
            assert title in page.get_text() and "OLD" not in page.get_text()
            assert f"Page {i+1} of 3" in " ".join(page.get_text().split()) and "Internal" in page.get_text()
            if not i:
                assert "NEW" in page.get_text()
                assert abs(page.search_for(title)[0].x0 - 90) < 2
    bounds = tab._run_js_json_sync("""(() => {
      const paper = document.querySelector('#page-sheet').getBoundingClientRect();
      const body = document.querySelector('.ProseMirror p').getBoundingClientRect();
      return [paper.width, body.left - paper.left, body.top - paper.top];
    })()""")
    print("Editor width and body origin in CSS pixels", bounds)
    assert all(abs(a-b) <= 1 for a,b in zip(bounds, (816,120,96)))
    tab.load_payload({"doc":{"type":"doc","content":[paragraph(f"Paragraph {i} with a short sentence.")
        for i in range(1,81)]}, "page_setup":{"page_size":"A4","margin":"Normal",
        "different_first_page":True,"header_text":"Later pages","show_page_numbers":True}})
    result.clear()
    tab.export_pdf(str(home/"flow.pdf"), lambda name,ok: result.append(ok))
    wait_for(lambda: result)
    assert result == [True]
    if "--keep" in sys.argv:
        shutil.copyfile(home/"flow.pdf", folder/"flow.pdf")
        w._serialize_word(tab, tab.get_payload_sync(strict=True), str(folder/"flow.docx"))
    with pymupdf.open(home/"flow.pdf") as flow:
        assert len(flow) > 1 and "Later pages" not in " ".join(flow[0].get_text().split())
        assert "Later pages" in " ".join(flow[1].get_text().split()), repr(flow[1].get_text()[-80:])
        assert sum(p.get_text().count("Paragraph") for p in flow) == 80
        print("Automatic page sizes", [p.get_text().count("Paragraph") for p in flow])
    print("PASS identical preview and direct PDF pixels, section sizes, margins, headers and review data")
finally:
    w.close()
    w.deleteLater()
    QCoreApplication.sendPostedEvents(None,QEvent.Type.DeferredDelete)
    QTimer.singleShot(150,app.quit)
    app.exec()
