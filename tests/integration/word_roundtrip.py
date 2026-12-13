"""Explicit integration test requiring desktop Word on Windows."""

from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from docx import Document

from docxkit.audit import audit_document
from docxkit.pipeline import run
from docxkit.word_layout import refresh_document


class WordRoundTrip(unittest.TestCase):
    def test_timeout_leaves_no_staged_document(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            draft, review = root / "draft.docx", root / "review.docx"
            Document().save(draft)
            result = refresh_document(draft, review, timeout=0.1)
            self.assertEqual(result["status"], "error", result)
            self.assertIn("timed out", result["reason"])
            self.assertFalse(review.exists())
            self.assertEqual(list(root.glob(".adk-refresh-*")), [])

    def test_adjacent_tables_and_code_boxes(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "report.toml"
            source.write_text('schema_version=1\nsources=["a.md","b.md"]\n[layout_checks]\ntable_splits=true',
                              encoding="utf-8")
            (root / "a.md").write_text("|a|b|\n|---|---|\n|1|2|\n", encoding="utf-8")
            (root / "b.md").write_text("|c|d|\n|---|---|\n|3|4|\n\n~~~\nalpha\n~~~\n\n~~~\nbeta\n~~~",
                                       encoding="utf-8")
            draft = root / "draft.docx"
            review = root / "review.docx"
            result = run(source, output=draft)
            self.assertEqual(result.status, 0, result.diagnostics)
            refresh = refresh_document(draft, review)
            self.assertEqual(refresh["status"], "passed", refresh)
            for path in (draft, review):
                self.assertEqual([len(table.rows) for table in Document(path).tables], [2, 2, 1, 1])
            audit = audit_document(review, source=source, require_word=True)
            self.assertEqual(audit.status, 0, (audit.diagnostics, audit.evidence["word_layout"]))
            self.assertEqual(audit.evidence["word_layout"]["tables_checked"], 2)


if __name__ == "__main__":
    unittest.main()
