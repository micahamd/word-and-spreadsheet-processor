"""Offline tests for both providers, worksheet tools and publication formats."""
import os
from pathlib import Path
from subprocess import TimeoutExpired
from tempfile import TemporaryDirectory
import threading
from types import SimpleNamespace
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZipFile, ZIP_STORED

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
from lxml import etree
from openpyxl import load_workbook
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication

from ai_chat import AISettings, CodexClient, ResponsesClient, get_llm_client
from core.publishing import publish
from core.sheet_tools import ChartData
from core.spreadsheet_io import load_workbook_to_engines, save_workbook_to_spreadsheet
from qt_app.ai_dock import AISettingsQtDialog
from qt_app.sheet_tools import ChartDialog
from qt_app.spreadsheet_view import FormulaTableModel, QtSpreadsheetTab
from spreadsheet_tab import FormulaEngine


class Providers(TestCase):
    def setUp(self):
        self.messages = [{"role": "user", "content": "Edit café"}]

    def test_responses_stream(self):
        client = ResponsesClient("unit-test")
        with patch.object(client, "_client") as sdk:
            create = sdk.return_value.__enter__.return_value.responses.create
            create.return_value.__iter__.return_value = [
                SimpleNamespace(type="response.output_text.delta", delta=part) for part in ["A", "B"]]
            self.assertEqual(list(client.send_message_stream(self.messages, images=["abc"], model="example")), ["A", "B"])
            args = create.call_args.kwargs
            self.assertFalse(args["store"])
            self.assertEqual(args["model"], "example")
            self.assertEqual(args["input"][0]["content"][1]["image_url"], "data:image/jpeg;base64,abc")
            self.assertIsInstance(self.messages[0]["content"], str)

    def test_sdk_stream_with_offline_transport(self):
        import openai
        try:
            import httpx2 as http
        except ImportError:
            import httpx as http

        def handle(request):
            self.assertEqual(request.url.path, "/v1/responses")
            event = '{"type":"response.output_text.delta","delta":"Hello","item_id":"a","output_index":0,"content_index":0,"sequence_number":1}'
            return http.Response(200, headers={"content-type": "text/event-stream"},
                                 content=f"data: {event}\n\ndata: [DONE]\n\n".encode())

        client = ResponsesClient()
        sdk = openai.OpenAI(api_key="test", base_url="https://example.invalid/v1",
                            http_client=http.Client(transport=http.MockTransport(handle)))
        with patch.object(client, "_client", return_value=sdk):
            self.assertEqual(list(client.send_message_stream(self.messages)), ["Hello"])

    def test_responses_cancelled_before_call(self):
        stop = threading.Event()
        stop.set()
        client = ResponsesClient()
        with patch.object(client, "_client") as sdk:
            self.assertEqual(list(client.send_message_stream(self.messages, cancel_event=stop)), [])
            sdk.assert_not_called()

    @patch("ai_chat.shutil.which", return_value="codex")
    @patch("ai_chat.subprocess.Popen")
    def test_codex_isolated_request(self, popen, _):
        process = popen.return_value.__enter__.return_value
        process.returncode = 0
        process.communicate.return_value = (b"reply", None)
        self.assertEqual(list(CodexClient().send_message_stream(self.messages, model="CLI default")), ["reply"])
        args = popen.call_args.args[0]
        self.assertIn("read-only", args)
        self.assertIn("--ephemeral", args)
        self.assertNotIn("--model", args)
        self.assertNotIn("café", " ".join(args))
        self.assertIn("café", process.communicate.call_args.args[0].decode())
        self.assertFalse(Path(popen.call_args.kwargs["cwd"]).exists())

    @patch("ai_chat.shutil.which", return_value="codex")
    @patch("ai_chat.subprocess.Popen")
    def test_codex_cancellation(self, popen, _):
        stop = threading.Event()
        process = popen.return_value.__enter__.return_value
        process.poll.return_value = None

        def communicate(*args, **kwargs):
            if not stop.is_set():
                stop.set()
                raise TimeoutExpired("codex", 0.2)

        process.communicate.side_effect = communicate
        self.assertEqual(list(CodexClient().send_message_stream(self.messages, cancel_event=stop)), [])
        process.kill.assert_called_once()


class Tools(TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication(["tests"])

    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.model = FormulaTableModel()
        self.engine = self.model.engine
        self.model.set_cells_batch({(0, 0): "Day", (0, 1): "Count", (1, 0): "Mon",
                                    (1, 1): "3", (2, 0): "Tue", (2, 1): "=B2+1"})

    def test_provider_selection(self):
        with patch.object(AISettings, "CONFIG_FILE", self.folder / "ai.json"):
            settings = AISettings()
            dialog = AISettingsQtDialog(settings=settings)
            self.addCleanup(dialog.deleteLater)
            for name, client in [("openai", ResponsesClient), ("codex", CodexClient)]:
                dialog.provider_combo.setCurrentIndex(dialog.provider_combo.findData(name))
                self.assertIsInstance(dialog._build_temp_client(), client)
                settings.provider = name
                self.assertIsInstance(get_llm_client(settings), client)
                self.assertEqual(dialog.model_combo.currentText(), settings.get_available_models()[0])

    def test_spoken_cells(self):
        sheet = QtSpreadsheetTab()
        sheet.model.set_cells_batch({(0, 0): "0", (0, 1): "=A1+2", (1, 0): "Summary"})
        self.assertEqual(sheet.speech_text(), "0, 2\nSummary")
        sheet.deleteLater()

    def test_distant_reference_is_included_once(self):
        sheet = QtSpreadsheetTab()
        sheet.model.set_cells_batch({(r, 0): str(r) for r in range(400)})
        sheet.model.set_cells_batch({(399, 1): "=A400+1"})
        ctx = sheet.get_ai_context("Explain B400", limit=1200)
        self.assertEqual(ctx.count("!B400:"), 1)
        self.assertIn("!A400: 399", ctx)
        self.assertIn("Partial context", ctx)
        ref = sheet.get_ai_context(reference=True)
        self.assertNotIn("spreadsheet-edits", ref)
        sheet.deleteLater()

    def test_invalid_paste_is_atomic(self):
        self.model.apply_style_to_cells([(1, 1)], "number_range", [0, 4])
        self.model.apply_style_to_cells([(1, 1)], "bold", True)
        self.model.clear_styles([(1, 1)])
        self.assertFalse(self.model.setData(self.model.index(1, 1), "-1"))
        self.assertEqual(self.model.set_cells_batch({(1, 0): "Oops", (1, 1): "6"}), 0)
        self.assertEqual(self.engine.get_raw(1, 0), "Mon")
        self.assertTrue(self.model.setData(self.model.index(1, 1), "4"))

    def test_highlight_tracks_formula_and_undo(self):
        index = self.model.index(2, 1)
        self.model.apply_style_to_cells([(2, 1)], "highlight_above", 4)
        self.assertIsNone(self.model.data(index, Qt.BackgroundRole))
        self.model.set_cells_batch({(1, 1): "10"})
        self.assertIsNotNone(self.model.data(index, Qt.BackgroundRole))
        self.model.undo()
        self.assertIsNone(self.model.data(index, Qt.BackgroundRole))

    def test_rules_roundtrip(self):
        self.model.apply_style_to_cells([(1, 1), (3, 1)], "number_range", [-5, 5])
        self.model.apply_style_to_cells([(1, 1), (2, 1)], "highlight_above", 2)
        for ext in ("xlsx", "mdsheet"):
            path = str(self.folder / ("book." + ext))
            save_workbook_to_spreadsheet([("Data", self.engine, {})], path)
            sheets, _ = load_workbook_to_engines(path)
            styles = sheets[0][1].cell_styles
            self.assertEqual(styles[3, 1]["number_range"], [-5, 5])
            self.assertNotIn("number_range", styles[2, 1])
            self.assertEqual(styles[1, 1]["highlight_above"], 2)

    def test_chart_preview_and_workbook(self):
        data = ChartData.from_selection(self.engine, ((0, 0), (2, 1)))
        self.assertEqual(data.series, [("Count", [3, 4])])
        dialog = ChartDialog(data)
        self.addCleanup(dialog.deleteLater)
        for index in [0, 1]:
            dialog.kind.setCurrentIndex(index)
            self.assertFalse(dialog.view.grab().isNull())
            self.assertEqual(len(dialog.view.chart().series()), 1)
            path = self.folder / f"chart{index}.xlsx"
            data.export(path, "Count", dialog.kind.currentText())
            book = load_workbook(path)
            self.assertEqual(book.active["B3"].value, 4)
            self.assertEqual(len(book.active._charts), 1)
            book.close()

    def test_attached_chart_survives_undo_switch_and_reload(self):
        sheet = QtSpreadsheetTab()
        self.addCleanup(sheet.deleteLater)
        sheet.model.set_cells_batch(self.engine.raw_cells)
        sheet.change_chart(None, {"title": "Volume", "kind": "Line", "bounds": [[0, 0], [2, 1]]})
        self.assertTrue(sheet.is_partial_export("data.csv"))
        sheet.undo()
        self.assertFalse(sheet.model.charts)
        sheet.redo()
        sheet.model.structural_edit("row", 0, 1)
        self.assertEqual(sheet.model.charts[0]["bounds"][0], (1, 0))
        sheet.undo()
        sheet.add_sheet("Other")
        self.assertFalse(sheet.model.charts)
        sheet.switch_to_sheet(0)
        for ext in ("xlsx", "mdsheet"):
            path = str(self.folder / ("live." + ext))
            self.assertTrue(sheet.save_file(path))
            sheets, _ = load_workbook_to_engines(path)
            spec = sheets[0][2]["charts"][0]
            self.assertEqual(spec["title"], "Volume")
            self.assertEqual(spec["kind"], "Line")
            self.assertEqual(spec["bounds"], [[0, 0], [2, 1]])

    def test_chart_trailing_deletion_shortens_selection(self):
        sheet = QtSpreadsheetTab()
        self.addCleanup(sheet.deleteLater)
        sheet.change_chart(None, {"title": "Test", "kind": "Column", "bounds": [[1, 1], [6, 3]]})
        sheet.model.structural_edit("row", 5, -2)
        self.assertEqual(sheet.model.charts[0]["bounds"][1], (4, 3))
        sheet.model.structural_edit("col", 3, -1)
        self.assertEqual(sheet.model.charts[0]["bounds"][1], (4, 2))

    def test_publication_image_and_link(self):
        doc = {"doc": {"type": "doc", "content": [
            {"type": "image", "attrs": {"src": "data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw=="}},
            {"type": "paragraph", "content": [{"type": "text", "text": "Learn",
              "marks": [{"type": "link", "attrs": {"href": "https://example.com/"}}]}]},
        ]}}
        path = self.folder / "image.epub"
        publish(doc, path, "Book")
        with ZipFile(path) as book:
            self.assertTrue(book.read("image0.gif").startswith(b"GIF"))
            self.assertIn(b'image0.gif', book.read("package.opf"))
            self.assertIn(b'https://example.com/', book.read("book.xhtml"))

    def test_publications(self):
        payload = {"doc": {"type": "doc", "content": [
            {"type": "heading", "attrs": {"level": 2}, "content": [{"type": "text", "text": "A & B"}]},
            {"type": "paragraph", "content": [
                {"type": "text", "text": "Reviewed", "marks": [{"type": "bold"}]},
                {"type": "text", "text": "Removed", "marks": [{"type": "deletion"}]}]},
        ]}, "comments": [{"text": "Private"}]}
        path = self.folder / "sample.epub"
        publish(payload, path, "Title & more", "Editor")
        with ZipFile(path) as book:
            self.assertEqual(book.infolist()[0].filename, "mimetype")
            self.assertEqual(book.infolist()[0].compress_type, ZIP_STORED)
            for name in ("META-INF/container.xml", "package.opf", "book.xhtml"):
                etree.fromstring(book.read(name))
            page = book.read("book.xhtml").decode()
            self.assertIn('href="#heading-1"', page)
            self.assertIn("<strong>Reviewed</strong>", page)
            self.assertNotIn("Removed", page)
            self.assertNotIn("Private", page)
        page = self.folder / "sample.html"
        publish(payload, page, "Title", epub=False)
        self.assertIn("A &amp; B", page.read_text(encoding="utf8"))
