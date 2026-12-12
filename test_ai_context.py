import unittest
from core.ai_context import document_context


def block(text, kind="paragraph", marks=None):
    return {"type": kind, "content": [{"type": "text", "text": text, "marks": marks or []}]}


class ContextTest(unittest.TestCase):
    def test_sections(self):
        data = {"doc": {"content": [block("First", "heading"), block("x"*30000),
                                     block("Warranty", "heading"), block("replacement parts")]}}
        result = document_context(data, "How long is the warranty?", limit=5000)
        self.assertIn("replacement parts", result)
        self.assertEqual(result.count("Warranty"), 1)
        self.assertIn("Partial context", result)
        self.assertLess(len(result), 5000)

    def test_review(self):
        data = {"doc": {"content": [
            block("old", marks=[{"type":"deletion","attrs":{"changeId":"r1","author":"Jane"}}]),
            block("new", marks=[{"type":"insertion","attrs":{"changeId":"r2"}},
                                {"type":"comment","attrs":{"commentId":"c1"}}])]},
            "comments":[{"id":"c1","quote":"new","text":"verify","resolved":True}]}
        current = document_context(data, include_comments=False)
        self.assertNotIn("old", current)
        self.assertNotIn("verify", current)
        review = document_context(data, revisions=True)
        self.assertIn("[deletion r1 Jane]old", review)
        self.assertIn("[insertion r2]new", review)
        self.assertIn("Resolved", review)
        self.assertEqual(review.count("new"), 1)
        self.assertNotIn("comment-actions", document_context(data, reference=True))
