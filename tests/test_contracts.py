"""Boundary cases shared by generation and delivery checks."""

import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

from agentdocxkit import style_names
from agentdocxkit.audit import audit_document
from agentdocxkit.audit_fields import _fields
from agentdocxkit.audit_layout import _section_page_fields
from agentdocxkit.diagnostics import Location
from agentdocxkit.model import CodeBlock, Equation, Figure, Reference, Table
from agentdocxkit.numbered import NUMBERED_BLOCKS
from agentdocxkit.pipeline import prepare, run
from agentdocxkit.profiles import load_profile
from agentdocxkit.word_layout import refresh_document
from agentdocxkit.word_styles import configure_document


class ContractTests(unittest.TestCase):
    def test_configured_styles_have_audit_roles(self):
        doc = Document()
        configure_document(doc, load_profile(), cover=True)
        roles = style_names.paragraph_roles(doc.styles)
        expected = {
            style_names.LIST: "列表",
            style_names.REFERENCES_HEADING: style_names.REFERENCES_HEADING,
            "Heading 1": "Heading 1",
        }
        for name in ("ADK Figure Caption", "ADK Table Caption", "ADK Code Caption", "ADK Equation", "ADK References"):
            expected[name] = name
        for name, role in expected.items():
            self.assertEqual(roles[doc.styles[name].style_id], role)

    def test_numbered_blocks_and_independent_output_checks(self):
        # Independent expectations: never derive the oracle from NUMBERED_BLOCKS.
        expected = {
            Figure: ("fig", "Figure", "ADK Figure Caption", "figure_caption"),
            Table: ("tab", "Table", "ADK Table Caption", "table_caption"),
            CodeBlock: ("code", "Listing", "ADK Code Caption", "code_caption"),
            Equation: ("eq", "Equation", None, "equations"),
            Reference: ("ref", "Reference", None, "references"),
        }
        profile = load_profile()
        self.assertEqual(set(NUMBERED_BLOCKS), set(expected))
        for block, (prefix, sequence, style, section) in expected.items():
            kind = NUMBERED_BLOCKS[block]
            self.assertEqual((kind.prefix, kind.sequence, kind.caption_style), (prefix, sequence, style))
            self.assertIs(kind.settings(profile), getattr(profile, section))

        source = Path(__file__).resolve().parents[1] / "skills/agentdocxkit/assets/single-report/report.md"
        with TemporaryDirectory() as folder:
            path = Path(folder) / "sample.docx"
            self.assertEqual(run(source, output=path).status, 0)
            self.assertEqual(audit_document(path, source=source).status, 0)
            doc = Document(path)
            labels = {}
            for para in doc.paragraphs:
                for code in para._p.xpath(".//w:instrText"):
                    if code.text.strip().startswith("SEQ "):
                        labels[code.text.split()[1]] = para
            self.assertEqual(
                {k: p.style.name for k, p in labels.items()},
                {
                    "Figure": "ADK Figure Caption",
                    "Table": "ADK Table Caption",
                    "Listing": "ADK Code Caption",
                    "Equation": "ADK Equation",
                    "Reference": "ADK References",
                },
            )
            figure = labels["Figure"]
            self.assertTrue(figure._p.getprevious().xpath(".//w:drawing"))
            for name in ("Listing", "Table"):
                self.assertEqual(labels[name]._p.getnext().tag, qn("w:tbl"))

            def rejected(code):
                doc.save(path)
                result = audit_document(path, source=source)
                self.assertEqual(result.status, 2)
                self.assertIn(code, {d.code for d in result.diagnostics})

            figure.style = "ADK Table Caption"
            rejected("DOCX_SOURCE_CHAPTER_CONTENT")
            figure.style = "ADK Figure Caption"
            picture = figure._p.getprevious()
            picture.addprevious(figure._p)
            rejected("DOCX_SOURCE_CHAPTER_CONTENT")
            picture.addnext(figure._p)
            field = labels["Reference"]._p.xpath(".//w:instrText")[0]
            field.text = field.text.replace("Reference", "Equation")
            rejected("DOCX_SOURCE_SEQUENCE_TARGET")

    def test_code_evidence_uses_document_style_id(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "imported.docx"
            doc = Document()
            configure_document(doc, load_profile())
            doc.styles[style_names.CODE].element.set(qn("w:styleId"), "CustomCodeId")
            doc.add_paragraph("sample", style_names.CODE)
            doc.save(path)
            self.assertEqual(audit_document(path).evidence["objects"]["code_blocks"], 1)

    def test_footer_inheritance_ends_at_explicit_empty_footer(self):
        doc = Document()
        footer = doc.sections[0].footer
        footer.paragraphs[0].text = "page"
        parts = {str(footer.part.partname)}
        doc.add_section()
        doc.add_section().footer.is_linked_to_previous = False
        self.assertEqual(_section_page_fields(doc, parts, Location(Path("sample.docx"))), ([True, True, False], []))

    def test_nested_toc_and_pageref_ranges(self):
        root = parse_xml(f"""<w:p {nsdecls("w")}>
            <w:fldChar w:fldCharType="begin"/><w:instrText>TOC</w:instrText>
            <w:fldChar w:fldCharType="separate"/>
            <w:fldChar w:fldCharType="begin"/><w:instrText>PAGEREF ref</w:instrText>
            <w:fldChar w:fldCharType="separate"/><w:t>1</w:t>
            <w:fldChar w:fldCharType="end"/><w:fldChar w:fldCharType="end"/>
        </w:p>""")
        fields, errors = _fields(root, {element: i for i, element in enumerate(root.iter())})
        self.assertEqual(errors, 0)
        self.assertEqual([(f.kind, f.start, f.end) for f in fields], [("TOC", 1, 9), ("PAGEREF", 4, 8)])

    def test_refresh_path_error_is_reported(self):
        with patch.object(Path, "resolve", side_effect=OSError("inaccessible")):
            result = refresh_document(Path("a.docx"), Path("b.docx"))
        self.assertEqual(result, {"status": "error", "reason": "inaccessible"})

    def test_deep_toml_diagnoses_the_correct_input(self):
        with TemporaryDirectory() as folder:
            source = Path(folder) / "a.md"
            source.write_text("example", encoding="utf8")
            invalid = source.with_suffix(".toml")
            invalid.write_text("items=" + "[" * 2000 + "]" * 2000, encoding="utf8")
            for result, code in [
                (prepare(invalid)[0], "PROJECT_TOML_INVALID"),
                (prepare(source, profile=invalid)[0], "PROFILE_TOML_INVALID"),
            ]:
                self.assertEqual(result.status, 2)
                self.assertEqual(result.diagnostics[0].code, code)
                self.assertEqual(result.diagnostics[0].location.path, invalid.resolve())

    def test_repeated_link_and_table_only_chapter(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            (root / "a.md").write_text("| A | B |\n|---|---|\n| 1 | 2 |", encoding="utf8")
            (root / "b.md").write_text("[a](https://example.org) [a](https://example.org)", encoding="utf8")
            source = root / "report.toml"
            source.write_text('schema_version=1\nsources=["a.md","b.md"]', encoding="utf8")
            path = root / "result.docx"
            self.assertEqual(run(source, output=path).status, 0)
            doc = Document(path)
            self.assertEqual(len(doc.element.xpath("//w:hyperlink")), 2)
            self.assertEqual(audit_document(path, source=source).status, 0)
            doc.tables[0].cell(1, 0).paragraphs[0].add_run("changed")
            doc.save(path)
            issue = audit_document(path, source=source).diagnostics[0]
            self.assertEqual(issue.code, "DOCX_SOURCE_CHAPTER_CONTENT")
            self.assertEqual(issue.location.path, (root / "a.md").resolve())
