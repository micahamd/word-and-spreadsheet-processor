"""Regression tests covering verified backend audit fixes."""

from __future__ import annotations

import base64
import io
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import MagicMock, patch
import zipfile

from docx import Document
from PIL import Image

from ai_chat import AnthropicClient, DeepSeekClient, GeminiClient, OllamaClient
from core.ai_context import document_context
from core.doc_compare import compare_and_combine_payloads
from core.docx_ast import prosemirror_to_docx
from core.markdown_ast import markdown_to_prosemirror, prosemirror_to_markdown
from core.publishing import publish
from document_image_extractor import DocumentImageExtractor


class TestBackendAuditRegressions(unittest.TestCase):
    def test_top_level_image_preserved_in_ai_context(self):
        payload = {
            "doc": {
                "type": "doc",
                "content": [
                    {"type": "image", "attrs": {"src": "data:image/png;base64,AAAA", "alt": "Quarterly Chart"}},
                    {"type": "paragraph", "content": [{"type": "text", "text": "Summary follows."}]},
                ],
            },
            "comments": [],
        }
        ctx = document_context(payload, query="chart")
        self.assertIn("Quarterly Chart", ctx)

    def test_markdown_preserves_footnotes_toc_and_adjacent_shape(self):
        doc_payload = {
            "doc": {
                "type": "doc",
                "content": [
                    {
                        "type": "tocBlock",
                        "attrs": {
                            "title": "Contents",
                            "entries": [{"level": 1, "text": "Intro"}, {"level": 2, "text": "Scope"}],
                        },
                    },
                    {
                        "type": "paragraph",
                        "content": [
                            {"type": "text", "text": "Claim"},
                            {"type": "footnote", "attrs": {"id": "fn1", "number": 1, "text": "Primary source."}},
                        ],
                    },
                ],
            },
            "comments": [],
        }
        md = prosemirror_to_markdown(doc_payload)
        self.assertIn("## Contents", md)
        self.assertIn("- Intro", md)
        self.assertIn("[^fn1]", md)
        self.assertIn("[^fn1]: Primary source.", md)

        parsed = markdown_to_prosemirror('Hello paragraph\n<!-- shape: {"shapeType":"hline"} -->\n')
        types = [b.get("type") for b in parsed["doc"]["content"]]
        self.assertIn("shapeBlock", types)

    def test_webp_image_exports_cleanly_to_docx_without_base64_leak(self):
        img = Image.new("RGB", (16, 16), (40, 120, 200))
        buf = io.BytesIO()
        img.save(buf, format="WEBP")
        b64 = base64.b64encode(buf.getvalue()).decode("ascii")
        data_uri = f"data:image/webp;base64,{b64}"

        payload = {
            "doc": {
                "type": "doc",
                "content": [
                    {"type": "paragraph", "content": [{"type": "text", "text": "Before image"}]},
                    {"type": "image", "attrs": {"src": data_uri, "alt": ""}},
                ],
            },
            "comments": [],
        }
        with tempfile.TemporaryDirectory() as td:
            out_path = Path(td) / "webp_test.docx"
            self.assertTrue(prosemirror_to_docx(payload, str(out_path)))
            doc = Document(str(out_path))
            full_text = "\n".join(p.text for p in doc.paragraphs)
            self.assertNotIn("data:image/webp", full_text)
            with zipfile.ZipFile(out_path, "r") as zf:
                media = [n for n in zf.namelist() if n.startswith("word/media/")]
                self.assertEqual(len(media), 1)

    def test_compare_combine_preserves_comment_on_second_occurrence(self):
        base = {
            "doc": {
                "type": "doc",
                "content": [
                    {"type": "paragraph", "content": [{"type": "text", "text": "Summary section."}]},
                    {"type": "paragraph", "content": [{"type": "text", "text": "Summary section."}]},
                ],
            },
            "comments": [],
        }
        revised = {
            "doc": {
                "type": "doc",
                "content": [
                    {"type": "paragraph", "content": [{"type": "text", "text": "Summary section."}]},
                    {
                        "type": "paragraph",
                        "content": [
                            {
                                "type": "text",
                                "text": "Summary section.",
                                "marks": [{"type": "comment", "attrs": {"commentId": "c1"}}],
                            }
                        ],
                    },
                ],
            },
            "comments": [
                {
                    "id": "c1",
                    "author": "Colleague",
                    "text": "Check this second occurrence",
                    "quote": "Summary section.",
                }
            ],
        }
        merged = compare_and_combine_payloads(base, revised, collaborator_author="Colleague")
        p0_marks = [
            m
            for n in merged["merged_doc"]["content"][0].get("content", [])
            for m in n.get("marks", [])
            if m.get("type") == "comment"
        ]
        p1_marks = [
            m
            for n in merged["merged_doc"]["content"][1].get("content", [])
            for m in n.get("marks", [])
            if m.get("type") == "comment"
        ]
        self.assertEqual(len(p0_marks), 0)
        self.assertEqual(len(p1_marks), 1)

    def test_publish_handles_wrapped_base64_and_null_heading_level(self):
        img = Image.new("RGB", (8, 8), (200, 50, 50))
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        raw_b64 = base64.b64encode(buf.getvalue()).decode("ascii")
        wrapped_b64 = "\n".join(raw_b64[i : i + 16] for i in range(0, len(raw_b64), 16))
        payload = {
            "doc": {
                "type": "doc",
                "content": [
                    {
                        "type": "heading",
                        "attrs": {"level": None},
                        "content": [{"type": "text", "text": "Title"}],
                    },
                    {"type": "image", "attrs": {"src": f"data:image/png;base64,{wrapped_b64}", "alt": "Dot"}},
                ],
            },
            "comments": [],
        }
        with tempfile.TemporaryDirectory() as td:
            out_epub = Path(td) / "book.epub"
            publish(payload, str(out_epub), "epub", "Book")
            self.assertTrue(out_epub.is_file())
            self.assertGreater(out_epub.stat().st_size, 0)

    def test_extractor_does_not_create_empty_assets_dir(self):
        with tempfile.TemporaryDirectory() as td:
            empty_docx = Path(td) / "plain.docx"
            doc = Document()
            doc.add_paragraph("No images here.")
            doc.save(empty_docx)
            out_dir = Path(td) / "plain_assets"
            _, imgs = DocumentImageExtractor.extract_from_office(str(empty_docx), str(out_dir), "No images")
            self.assertEqual(imgs, {})
            self.assertFalse(out_dir.exists())

    def test_ollama_does_not_mutate_caller_message_dict(self):
        msg = {"role": "user", "content": "Describe this"}
        fake_cli = MagicMock()
        fake_cli.chat.return_value = iter([{"message": {"content": "ok"}}])
        with patch("ai_chat.OLLAMA_AVAILABLE", True):
            client = OllamaClient()
            with patch.object(client, "_get_client", return_value=fake_cli):
                chunks = list(client.send_message_stream([msg], images=["AAAA"]))
            self.assertEqual("".join(chunks), "ok")
        self.assertNotIn("images", msg)

    def test_api_clients_test_connection_reinit_after_api_key_change(self):
        fake_anth = MagicMock()
        anth_mod = MagicMock(Anthropic=MagicMock(return_value=fake_anth))
        with (
            patch("ai_chat.ANTHROPIC_AVAILABLE", True),
            patch("ai_chat.import_module", return_value=anth_mod),
        ):
            c = AnthropicClient(api_key="")
            c.api_key = "sk-test"
            ok, msg = c.test_connection()
            self.assertTrue(ok, msg)
            anth_mod.Anthropic.assert_called_once_with(api_key="sk-test")

        fake_gem = MagicMock()
        gem_mod = MagicMock(Client=MagicMock(return_value=fake_gem))
        with (
            patch("ai_chat.GEMINI_AVAILABLE", True),
            patch("ai_chat.import_module", return_value=gem_mod),
        ):
            c = GeminiClient(api_key="")
            c.api_key = "gem-test"
            ok, msg = c.test_connection()
            self.assertTrue(ok, msg)
            self.assertEqual(
                fake_gem.models.generate_content.call_args.kwargs.get("model"),
                GeminiClient.DEFAULT_MODELS[0],
            )

        fake_ds = MagicMock()
        ds_mod = MagicMock(OpenAI=MagicMock(return_value=fake_ds))
        with (
            patch("ai_chat.OPENAI_AVAILABLE", True),
            patch("ai_chat.import_module", return_value=ds_mod),
        ):
            c = DeepSeekClient(api_key="")
            c.api_key = "ds-test"
            ok, msg = c.test_connection()
            self.assertTrue(ok, msg)
            ds_mod.OpenAI.assert_called_once_with(
                api_key="ds-test",
                base_url="https://api.deepseek.com",
            )


if __name__ == "__main__":
    unittest.main()
