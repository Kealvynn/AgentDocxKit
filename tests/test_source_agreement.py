"""Preparation, rendering and source-audit agreement on Markdown boundary cases."""

from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from docx import Document
from PIL import Image

from agentdocxkit.audit import audit_document
from agentdocxkit.pipeline import run


class SourceAgreementTests(TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name).resolve()  # Windows TEMP may use an 8.3 alias.
        self.source = self.root / "sample.md"
        self.output = self.root / "sample.docx"

    def build(self, text):
        self.source.write_text(text, encoding="utf8")
        result = run(self.source, output=self.output, force=True)
        self.assertEqual(result.status, 0, result.diagnostics)
        audit = audit_document(self.output, source=self.source)
        self.assertEqual(audit.status, 0, audit.diagnostics)
        return Document(self.output)

    def test_blank_blocks_and_visible_neighbors(self):
        for blank in ("\u3000", "&nbsp;", "`   `", "**&nbsp;**"):
            with self.subTest(blank=blank):
                doc = self.build(f"# Title\n\n{blank}\n\nA  B\n\n$x$\n\n~~~\n    x\n~~~")
                self.assertIn("A  B", [p.text for p in doc.paragraphs])
                self.assertEqual(doc.tables[0].cell(0, 0).text, "    x")
                self.assertEqual(len(doc.element.xpath("//m:oMath")), 1)
                para = next(p for p in doc.paragraphs if p.text == "A  B")
                para._p.getparent().remove(para._p)
                doc.save(self.output)
                self.assertEqual(audit_document(self.output, source=self.source).status, 2)

    def test_invisible_labels(self):
        for text in ("# &nbsp;", "[](https://example.org)", "[&nbsp;](https://example.org)"):
            with self.subTest(text=text):
                self.source.write_text("Intro\n\n" + text, encoding="utf8")
                result = run(self.source)
                self.assertEqual(result.status, 2)
                self.assertEqual(result.diagnostics[0].location.line, 3)

    def test_table_whitespace(self):
        for space in (" ", "\u3000", "\xa0"):
            with self.subTest(space=space):
                table = f"| A | B |\n|---|---|\n{space}| a\\|b | c |{space}"
                doc = self.build(table)
                self.assertEqual(doc.tables[0].cell(1, 0).text, "a|b")
                self.source.write_text(table + "\n| a | b | c |", encoding="utf8")
                issue = run(self.source).diagnostics[0]
                self.assertEqual((issue.code, issue.location.line), ("TABLE_EXTRA_CELLS", 4))

    def test_picture_rounding_before_publish(self):
        Image.new("RGB", (200, 1)).save(self.root / "wide.png")
        self.output.write_bytes(b"previous")
        for width in ("1e-9", "0.00001"):
            with self.subTest(width=width):
                self.source.write_text(f"![wide](wide.png)\n\n{{: width_cm={width} }}", encoding="utf8")
                for output in (None, self.output):
                    result = run(self.source, output=output, force=True)
                    self.assertEqual(result.status, 2)
                    issue = result.diagnostics[0]
                    self.assertEqual((issue.code, issue.location.line), ("IMAGE_SIZE_INVALID", 3))
                self.assertEqual(self.output.read_bytes(), b"previous")
        self.build("![wide](wide.png)\n\n{: width_cm=0.1 }")

    def test_cover_and_body_dimensions(self):
        Image.new("RGB", (9000, 1)).save(self.root / "wide.png")
        self.source.write_text("![wide](wide.png)", encoding="utf8")
        project = self.root / "report.toml"
        project.write_text(
            'schema_version=1\nsources=["sample.md"]\n[cover]\ntitle="Cover"\nlogo="wide.png"', encoding="utf8"
        )
        profile = self.root / "layout.toml"
        profile.write_text("schema_version=1\n[cover]\nlogo_width_cm=0.01\n[figures]\nwidth_cm=0.01", encoding="utf8")
        result = run(project, profile=profile)
        self.assertEqual(
            {d.location.path for d in result.diagnostics if d.code == "IMAGE_SIZE_INVALID"}, {project, self.source}
        )
        result = run(project, output=self.output)
        self.assertEqual(result.status, 0, result.diagnostics)
        self.assertEqual(audit_document(self.output, source=project).status, 0)
        original = self.output.read_bytes()
        for i in (0, 1):
            for query, attr in (("//wp:extent", "cx"), ("//pic:spPr/a:xfrm/a:ext", "cy")):
                with self.subTest(index=i, query=query):
                    self.output.write_bytes(original)
                    doc = Document(self.output)
                    doc.element.xpath(query)[i].set(attr, "0")
                    doc.save(self.output)
                    result = audit_document(self.output)
                    self.assertIn("DOCX_IMAGE_SIZE_INVALID", {d.code for d in result.diagnostics})

    def test_invalid_links_in_table_and_caption(self):
        self.source.write_text(
            '| A | B |\n|---|---|\n| [x](file:/bad) | y |\n\n{: caption="[x](file:/bad)" }', encoding="utf8"
        )
        issues = run(self.source).diagnostics
        self.assertEqual([i.location.line for i in issues], [3, 5])

    def test_rejected_destinations_are_local(self):
        paths = []
        for name in ("a", "b"):
            path = self.root / name / "same.md"
            path.parent.mkdir()
            path.write_text(
                "`[example](file:/bad)`\n\nIntro\n\n![img](javascript:foo)\n\n[x](file:/bad)\n[y](file:/bad)\n\n[ref]: file:/bad",
                encoding="utf8",
            )
            paths.append(path)
        project = self.root / "report.toml"
        project.write_text('schema_version=1\nsources=["a/same.md","b/same.md"]', encoding="utf8")
        result = run(project)
        self.assertEqual(result.status, 2)
        self.assertCountEqual(
            [(d.location.path, d.location.line) for d in result.diagnostics],
            [(p, line) for p in paths for line in (5, 7, 8, 10)],
        )
