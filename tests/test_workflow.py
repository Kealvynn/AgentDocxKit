"""End-to-end invariants at the boundaries of analysis, generation and inspection."""

from contextlib import redirect_stderr, redirect_stdout
from hashlib import sha256
from io import StringIO
from unittest.mock import patch

from docx import Document
from docx.oxml.ns import qn
from PIL import Image
from report_support import ReportCase

from agentdocxkit.audit import audit_document
from agentdocxkit.cli import main
from agentdocxkit.pipeline import run
from agentdocxkit.preparation.document import prepare


class DocumentWorkflow(ReportCase):
    def test_invalid_reference_never_becomes_renderable(self):
        self.write("See [@fig:missing].")
        self.output.write_bytes(b"keep")
        with patch("agentdocxkit.preparation.document.ReadyDocument") as construct:
            result = run(self.source, output=self.output, force=True)
            construct.assert_not_called()
        self.assertEqual(result.status, 2)
        self.assertIn("REFERENCE_NOT_FOUND", [d.code for d in result.diagnostics])
        self.assertEqual(self.output.read_bytes(), b"keep")

    def test_identifiers_and_references_across_cover_and_repeated_pictures(self):
        for name, color in (("a", "red"), ("b", "blue")):
            Image.new("RGB", (24, 12), color).save(self.root / f"{name}.png")
        self.write(
            "See [@fig:a].\n\n"
            + "\n\n".join(
                f'![{key}]({key[0]}.png)\n\n{{: id="fig:{key}", caption="{key}" }}' for key in ("a", "b", "a2")
            )
        )
        project = self.root / "report.toml"
        project.write_text(
            f'schema_version=1\nsources=["{self.source.name}"]\n[cover]\ntitle="Demo"\nlogo="b.png"', encoding="utf8"
        )
        result, ready = prepare(project)
        self.assertEqual(result.status, 0, result.diagnostics)
        with self.assertRaises(TypeError):
            ready.semantics.targets["fig:a"] = ready.semantics.targets["fig:b"]
        self.assertEqual(run(project, output=self.output).status, 0)
        doc = Document(self.output)
        drawings = list(doc.element.iter(qn("wp:docPr")))
        self.assertEqual(len(drawings), 4)
        self.assertEqual(len({e.get("id") for e in drawings}), 4)
        images = [doc.part.related_parts[e.get(qn("r:embed"))].blob for e in doc.element.iter(qn("a:blip"))]
        self.assertEqual(images, [(self.root / f"{key}.png").read_bytes() for key in "baba"])
        self.assertEqual(audit_document(self.output, source=project).status, 0)
        ref = next(e for e in doc.element.iter(qn("w:instrText")) if e.text.strip().startswith("REF "))
        bookmarks = {e.get(qn("w:name")) for e in doc.element.iter(qn("w:bookmarkStart"))}
        old = ref.text.split()[1]
        target = ready.semantics.targets["fig:b"].bookmark
        self.assertIn(target, bookmarks)
        self.assertNotEqual(old, target)
        ref.text = ref.text.replace(old, target)
        doc.save(self.output)
        digest = sha256(self.output.read_bytes()).digest()
        audit = audit_document(self.output, source=project)
        self.assertEqual(audit.status, 2)
        self.assertIn("DOCX_SOURCE_REF_MISSING", [d.code for d in audit.diagnostics])
        self.assertEqual(sha256(self.output.read_bytes()).digest(), digest)

    def test_page_limits_are_independent_of_desktop_and_structure(self):
        self.write("Body")
        project = self.root / "report.toml"
        project.write_text(
            f'schema_version=1\nsources=["{self.source.name}"]\n[layout_checks]\nmin_pages=2\nmax_pages=3',
            encoding="utf8",
        )
        self.assertEqual(run(project, output=self.output).status, 0)
        for pages, expected in ((1, 2), (2, 0), (3, 0), (4, 2)):
            measured = {"status": "passed", "issues": [], "headings": [], "pages": pages}
            with self.subTest(pages=pages), patch("agentdocxkit.audit.inspect_layout", return_value=measured):
                result = audit_document(self.output, source=project, require_word=True)
                self.assertEqual(result.status, expected)
                self.assertEqual(result.evidence["structure_status"], "passed")
                layout = result.evidence["word_layout"]
                self.assertEqual(layout["status"], "failed" if expected else "passed")
                self.assertEqual([i["code"] for i in layout["issues"]], ["WORD_TOTAL_PAGES"] if expected else [])
                self.assertEqual(measured["issues"], [])

    def test_text_internal_error_has_same_exit_status_as_json(self):
        with (
            patch("agentdocxkit.cli.run", side_effect=RuntimeError("test failure")),
            redirect_stderr(StringIO()) as err,
        ):
            self.assertEqual(main(["check", str(self.source)]), 1)
        self.assertIn("test failure", err.getvalue())

    def test_strict_skip_reports_successful_static_check_separately(self):
        self.write("Body")
        self.build()
        with (
            patch("agentdocxkit.audit.inspect_layout", return_value={"status": "skipped", "reason": "offline"}),
            redirect_stdout(StringIO()) as out,
            redirect_stderr(StringIO()) as err,
        ):
            self.assertEqual(main(["audit", str(self.output), "--require-word"]), 2)
        self.assertIn("结构检查通过", out.getvalue())
        self.assertIn("offline", err.getvalue())
