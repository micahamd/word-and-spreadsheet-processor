"""Regression tests using real Office packages and isolated Qt widgets."""

from datetime import datetime
import os
from pathlib import Path
import tempfile
import unittest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from docx import Document
from docx.shared import Inches
from openpyxl import Workbook, load_workbook
from PySide6.QtWidgets import QApplication

from core.docx_ast import docx_to_prosemirror, prosemirror_to_docx
from core.markdown_ast import markdown_to_prosemirror, prosemirror_to_markdown
from core.safe_save import save_atomic
from core.spreadsheet_io import load_workbook_to_engines, save_workbook_to_spreadsheet
from qt_app.ribbon import WordRibbon
from qt_app.spreadsheet_view import QtSpreadsheetTab
from spreadsheet_tab import FormulaEngine, rename_sheet_refs


class OfficeTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def test_failed_conversion_does_not_truncate(self):
        path = self.root / "draft.docx"
        path.write_bytes(b"original")

        def fail(dest):
            Path(dest).write_bytes(b"partial")
            raise ValueError("conversion failed")

        with self.assertRaises(ValueError):
            save_atomic(path, fail, set())
        self.assertEqual(path.read_bytes(), b"original")
        self.assertEqual(list(self.root.iterdir()), [path])

    def test_first_office_save_keeps_one_original(self):
        path = self.root / "report.xlsx"
        path.write_bytes(b"original")
        protected = set()
        for value in (b"first", b"second"):
            save_atomic(path, lambda dest: Path(dest).write_bytes(value), protected)
        self.assertEqual(path.read_bytes(), b"second")
        self.assertEqual([p.read_bytes() for p in self.root.glob("*.original-*.xlsx")], [b"original"])

    def test_conservative_docx_patch(self):
        import copy
        from zipfile import ZipFile
        from core.docx_ast import preserve_docx_text
        doc = Document()
        doc.add_paragraph("Original")
        source, out = self.root / "a.docx", self.root / "b.docx"
        doc.save(source)
        with ZipFile(source, "a") as archive:
            archive.writestr("customXml/untouched.xml", "<test/>")
        before = docx_to_prosemirror(str(source))
        after = copy.deepcopy(before)
        node = after["doc"]["content"][0]["content"][0]
        node["text"] = "Updated"
        self.assertTrue(preserve_docx_text(source, before, after, out))
        self.assertEqual(Document(out).paragraphs[0].text, "Updated")
        with ZipFile(out) as archive:
            self.assertEqual(archive.read("customXml/untouched.xml"), b"<test/>")
        node["marks"] = [{"type":"bold"}]
        self.assertTrue(preserve_docx_text(source, before, after, out))
        self.assertTrue(Document(out).paragraphs[0].runs[0].bold)
        after["doc"]["content"].append({"type":"paragraph"})
        self.assertFalse(preserve_docx_text(source, before, after, out))

    def test_word_package_review_and_tables(self):
        from core.docx_ast import preserve_docx_text
        import copy
        doc = Document()
        doc.sections[0].header.paragraphs[0].text = "Confidential"
        doc.add_paragraph("Draft", style="Subtitle")
        doc.add_table(1, 1).cell(0, 0).text = "Quantity"
        path = self.root / "original.docx"
        doc.save(path)
        for i in range(4):
            before = docx_to_prosemirror(str(path))
            after = copy.deepcopy(before)
            blocks = after["doc"]["content"]
            if i == 0:
                blocks[1]["content"][0]["content"][0]["content"][0]["content"][0]["text"] = "Price"
                blocks[0]["content"][0]["marks"] = [{"type":"comment","attrs":{"commentId":"c1"}}]
                after["comments"] = [{"id":"c1","text":"Review this","author":"Sam"}]
            elif i == 1:
                after["comments"][0]["replies"].append({"id":"r1","text":"Confirmed","author":"Lee"})
                after["comments"][0]["resolved"] = True
            elif i == 2:
                blocks.insert(1, {"type":"paragraph","content":[{"type":"text","text":"New line"}]})
            else:
                blocks[1]["content"][0]["marks"] = [{"type":"insertion","attrs":{"author":"Lee"}}]
            out = self.root / f"edit{i}.docx"
            self.assertTrue(preserve_docx_text(path, before, after, out), i)
            path = out
        result = Document(path)
        self.assertEqual(result.sections[0].header.paragraphs[0].text, "Confidential")
        self.assertEqual(result.paragraphs[0].style.name, "Subtitle")
        self.assertEqual(result.tables[0].cell(0, 0).text, "Price")
        final = docx_to_prosemirror(str(path))
        self.assertTrue(final["comments"][0]["resolved"])
        self.assertEqual(final["comments"][0]["replies"][0]["text"], "Confirmed")
        self.assertIn("insertion", str(final["doc"]))

    def test_docx_roundtrip(self):
        original = self.root / "source.docx"
        doc = Document()
        doc.add_paragraph().add_run("Résumé").bold = True
        doc.add_table(1, 1).cell(0, 0).text = "Total"
        section = doc.sections[0]
        section.header.paragraphs[0].text = "Quarterly"
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(1.2)
        section.left_margin = Inches(1.3)
        doc.save(original)
        payload = docx_to_prosemirror(str(original))
        out = self.root / "edited.docx"
        prosemirror_to_docx(payload, str(out))
        result = Document(out)
        self.assertEqual(result.paragraphs[0].text, "Résumé")
        self.assertTrue(result.paragraphs[0].runs[0].bold)
        self.assertEqual(result.tables[0].cell(0, 0).text, "Total")
        self.assertEqual(result.sections[0].header.paragraphs[0].text, "Quarterly")
        for side in ("top", "bottom", "left"):
            self.assertEqual(getattr(result.sections[0], side + "_margin"), getattr(section, side + "_margin"))

    def test_no_page_numbers_added_to_plain_docx(self):
        path = self.root / "plain.docx"
        Document().save(path)
        self.assertFalse(docx_to_prosemirror(str(path))["page_setup"]["show_page_numbers"])

    def test_markdown_layout(self):
        payload = markdown_to_prosemirror("Hello")
        payload["page_setup"].update(margin_top_in=0.8, margin_bottom_in=1.2)
        setup = markdown_to_prosemirror(prosemirror_to_markdown(payload))["page_setup"]
        self.assertEqual((setup["margin_top_in"], setup["margin_bottom_in"]), (0.8, 1.2))

    def test_xlsx_types_and_formulas(self):
        original = self.root / "source.xlsx"
        workbook = Workbook()
        workbook.active.append([True, datetime(2026, 1, 1), "123", "001", 5, "=E1+1"])
        workbook.create_sheet("Report")["A1"] = "=Sheet!E1"
        workbook.active = 1
        workbook.save(original)
        sheets, active = load_workbook_to_engines(str(original))
        self.assertEqual(sheets[1][1].get_value(0, 0), 5)
        out = self.root / "edited.xlsx"
        save_workbook_to_spreadsheet(sheets, str(out), active)
        saved = load_workbook(out)
        self.addCleanup(saved.close)
        self.assertEqual(saved.active.title, "Report")
        self.assertEqual([c.data_type for c in saved["Sheet"][1]], list("bdssnf"))
        self.assertEqual(saved["Sheet"]["F1"].value, "=E1+1")
        self.assertEqual(saved["Sheet"]["D1"].value, "001")

    def test_round_half_away_from_zero(self):
        engine = FormulaEngine()
        for args, expected in [("2.15,1", 2.2), ("-2.5,0", -3), ("25,-1", 30), ("2.5,0", 3)]:
            engine.set_cell(0, 0, f"=ROUND({args})")
            self.assertEqual(engine.get_value(0, 0), expected)

    def test_rename_preserves_literals_and_external_refs(self):
        raw = """=SUM(Sales!A1,'SALES'!$A$2,"Sales!A1",[File]Sales!A1)"""
        expected = """=SUM('O''Brien'!A1,'O''Brien'!$A$2,"Sales!A1",[File]Sales!A1)"""
        self.assertEqual(rename_sheet_refs(raw, "Sales", "O'Brien"), expected)


class WidgetTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_rename_undo(self):
        tab = QtSpreadsheetTab()
        self.addCleanup(tab.deleteLater)
        tab.new_empty()
        tab.model.set_cells_batch({(0, 0): "42"})
        tab.add_sheet("Report")
        tab.model.set_cells_batch({(0, 0): "=Sheet1!A1"})
        self.assertTrue(tab.rename_sheet(0, "Net Sales"))
        self.assertEqual(tab.engine.get_value(0, 0), 42)
        tab.undo()
        tab.redo()
        self.assertEqual(tab.engine.get_raw(0, 0), "='Net Sales'!A1")
        self.assertEqual(tab.engine.get_value(0, 0), 42)

    def test_csv_export_keeps_workbook_dirty(self):
        tab = QtSpreadsheetTab()
        self.addCleanup(tab.deleteLater)
        tab.new_empty()
        tab.add_sheet("Report")
        tab.model.set_cells_batch({(0, 0): "42"})
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "report.csv"
            self.assertFalse(tab.save_file(str(path)))
            self.assertTrue(tab.export_active_sheet(str(path)))
            self.assertEqual(path.read_text().strip(), "42")
            self.assertTrue(tab.is_modified())
            self.assertIsNone(tab.file_path)

    def test_ribbon_narrow_width(self):
        ribbon = WordRibbon()
        self.addCleanup(ribbon.deleteLater)
        ribbon.resize(740, ribbon.sizeHint().height())
        ribbon.show()
        self.app.processEvents()
        self.assertLessEqual(ribbon.minimumSizeHint().width(), 740)
        self.assertLessEqual(ribbon._quick_bar.layout().minimumSize().width(), ribbon.width())
        self.assertGreater(ribbon.tabs.widget(0).horizontalScrollBar().maximum(), 0)
        ribbon.close()
