"""External cover audit against real package data, including unmodified identifiers."""

from io import BytesIO

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from PIL import Image
from report_support import ReportCase

from agentdocxkit.audit import audit_document
from agentdocxkit.ooxml.xml import node
from agentdocxkit.pipeline import run


def picture(color, compression=6):
    stream = BytesIO()
    Image.new("RGB", (20, 20), color).save(stream, format="PNG", compress_level=compression)
    return stream.getvalue()


def remove(element):
    element.getparent().remove(element)


class CoverAuditTests(ReportCase):
    def setUp(self):
        super().setUp()
        self.cover = self.root / "cover.docx"
        self.source = self.root / "report.toml"
        self.write(
            'schema_version=1\nsources=["body.md"]\nfront_sources=["front.md"]\nprofile="layout.toml"\n[cover]\ndocx="cover.docx"'
        )
        (self.root / "body.md").write_text("# Chapter\n\nText", encoding="utf8")
        (self.root / "front.md").write_text("Abstract", encoding="utf8")
        (self.root / "layout.toml").write_text("schema_version=1\n[contents]\nenabled=true", encoding="utf8")
        src = Document()
        p = src.add_paragraph("Student\tAlice\n")
        p.add_run().add_picture(BytesIO(picture("red")))
        table = src.add_table(2, 2)
        table.cell(0, 0).merge(table.cell(0, 1)).text = "Report"
        table.cell(1, 1).text = "ID-6688"
        section = src.sections[0]
        section.header.paragraphs[0].add_run().add_picture(BytesIO(picture("blue")))
        section.header.add_table(1, 1, 1000000).cell(0, 0).text = "School"
        section.footer.paragraphs[0].text = "Private"
        src.save(self.cover)
        self.build()
        self.draft = self.output.read_bytes()

    def test_cover_bookmark_placement(self):
        for placement in ("none", "run", "paragraph"):
            with self.subTest(placement=placement):
                src = Document()
                p = src.add_paragraph("Cover")
                if placement != "none":
                    target = p._p if placement == "paragraph" else p.runs[0]._r
                    target.addprevious(node("bookmarkStart", id=42, name="CoverMark"))
                    target.addnext(node("bookmarkEnd", id=42))
                src.save(self.cover)
                self.output.unlink()
                self.build()
                result = audit_document(self.output, source=self.source)
                self.assertEqual(result.status, 0, result.diagnostics)
                self.assertEqual(result.evidence["source_comparison"]["cover_blocks_checked"], 1)

    def test_control_on_either_side_of_cover_break(self):
        for before, code in ((True, "COVER_DOCX_UNSUPPORTED"), (False, "DOCX_SOURCE_UNSUPPORTED_CONTENT")):
            d = Document(BytesIO(self.draft))
            boundary = d.paragraphs[1]._p
            control = node("sdt")
            control.append(d.add_paragraph("Unexpected")._p)
            (boundary.addprevious if before else boundary.addnext)(control)
            d.save(self.output)
            result = audit_document(self.output, source=self.source)
            self.assertIn(code, {i.code for i in result.diagnostics})

    def test_nonstandard_cover_tab_stop(self):
        d = Document(BytesIO(self.draft))
        d.settings.element.find(qn("w:defaultTabStop")).set(qn("w:val"), "600")
        d.save(self.output)
        result = audit_document(self.output, source=self.source)
        self.assertIn("COVER_DOCX_UNSUPPORTED", {i.code for i in result.diagnostics})

    def change(self, mutation, code=None, where=None):
        d = Document(BytesIO(self.draft))
        identifier = d.core_properties.identifier
        mutation(d)
        self.assertEqual(d.core_properties.identifier, identifier)
        d.save(self.output)
        result = audit_document(self.output, source=self.source)
        if code is None:
            self.assertEqual(result.status, 0, result.diagnostics)
            return
        self.assertEqual(result.status, 2, result.diagnostics)
        self.assertNotIn("DOCX_SOURCE_CONTENT_OUTSIDE_CHAPTER", {i.code for i in result.diagnostics})
        found = [issue for issue in result.diagnostics if issue.code == code]
        self.assertTrue(found, result.diagnostics)
        issue = found[0]
        self.assertEqual(issue.location.path, self.cover)
        self.assertIn(where, issue.message)
        self.assertNotIn("Alice", issue.message)
        self.assertNotIn("ID-6688", issue.message)

    def test_text_objects_and_header_tampering(self):
        for case, mutate, where in (
            ("name", lambda d: setattr(d.paragraphs[0].runs[0], "text", "Student\tBob\n"), "block 1"),
            ("number", lambda d: setattr(d.tables[0].cell(1, 1), "text", "ID-0000"), "block 2 row 2 column 2"),
            ("table", lambda d: remove(d.tables[0]._tbl), "block 2"),
            ("merge", lambda d: d.tables[0].cell(1, 0).merge(d.tables[0].cell(1, 1)), "block 2"),
            ("header", lambda d: remove(d.sections[0]._sectPr.xpath("./w:headerReference")[0]), "headerReference"),
            ("footer", lambda d: setattr(d.sections[0].footer.paragraphs[0], "text", "Changed"), "footerReference"),
            ("logo", lambda d: remove(d.paragraphs[0]._p.xpath(".//w:drawing")[0]), "block 1"),
            (
                "header logo",
                lambda d: remove(d.sections[0].header._element.xpath(".//w:drawing")[0]),
                "headerReference",
            ),
            ("replace", lambda d: self.replace_image(d, picture("green")), "image"),
            ("order", lambda d: d.paragraphs[0]._p.addprevious(d.tables[0]._tbl), "block 1"),
            ("linebreak", lambda d: setattr(d.paragraphs[0].runs[0], "text", "Student\tAlice"), "block 1"),
            ("tab", lambda d: setattr(d.paragraphs[0].runs[0], "text", "Student Alice\n"), "block 1"),
            ("header mode", lambda d: setattr(d.sections[0], "different_first_page_header_footer", True), "first-page"),
            ("boundary text", lambda d: d.paragraphs[1].add_run("Extra"), "section break paragraph"),
        ):
            with self.subTest(case=case):
                self.change(mutate, "DOCX_COVER_CONTENT_MISMATCH", where)

    @staticmethod
    def replace_image(doc, data):
        rid = doc.element.xpath("//a:blip/@r:embed")[0]
        doc.part.related_parts[rid]._blob = data

    def test_word_equivalent_changes(self):
        def equivalent(d):
            p = d.paragraphs[0]
            p.runs[0].text = "Student\t"
            p.runs[1]._r.addprevious(p.add_run("Alice\n")._r)
            self.replace_image(d, picture("red", 0))
            d.add_section()

        self.change(equivalent)

    def test_cover_page_setup(self):
        for field, label in (
            ("page_width", "paper size"),
            ("page_height", "paper size"),
            ("orientation", "orientation"),
            ("left_margin", "margins"),
            ("right_margin", "margins"),
            ("top_margin", "margins"),
            ("bottom_margin", "margins"),
            ("gutter", "margins"),
            ("header_distance", "header or footer distance"),
            ("footer_distance", "header or footer distance"),
        ):
            with self.subTest(field=field):
                value = WD_ORIENT.LANDSCAPE if field == "orientation" else 123456
                self.change(
                    lambda d, key=field, v=value: setattr(d.sections[0], key, v), "DOCX_COVER_CONTENT_MISMATCH", label
                )
        self.change(lambda d: d.sections[0]._sectPr.pgSz.set(qn("w:orient"), "portrait"))

    def test_section_boundaries(self):
        for case, mutation in (
            ("delete", lambda d: remove(d.paragraphs[1]._p)),
            ("abstract", lambda d: d.paragraphs[2]._p.addnext(d.paragraphs[1]._p)),
            (
                "toc",
                lambda d: d.element.xpath("//w:p[.//w:instrText[contains(.,'TOC')]]")[0].addnext(d.paragraphs[1]._p),
            ),
            ("body", lambda d: remove(d.element.xpath('//w:bookmarkStart[@w:name="_ADKBodyStart"]')[0])),
            ("continuous", lambda d: setattr(d.sections[1], "start_type", 0)),
        ):
            with self.subTest(case=case):
                self.change(mutation, "DOCX_COVER_MISSING", "first section")

    def test_forbidden_fields_and_inheritance(self):
        self.change(
            lambda d: d.paragraphs[0]._p.append(node("fldSimple", instr="DATE")), "COVER_DOCX_FIELD", "document.xml"
        )
        self.change(
            lambda d: d.sections[0].footer.paragraphs[0]._p.append(node("fldSimple", instr="DATE")),
            "COVER_DOCX_FIELD",
            "footer",
        )
        for name in ("header", "footer"):
            with self.subTest(name=name):
                self.change(
                    lambda d, n=name: setattr(getattr(d.sections[1], n), "is_linked_to_previous", True),
                    "DOCX_COVER_INHERITANCE",
                    "Section 2",
                )

    def test_global_checks_without_manifest(self):
        for code, mutate in (
            ("DOCX_TABLE_STRUCTURE", lambda h: remove(h.tables[0]._tbl.tblGrid)),
            ("DOCX_RELATIONSHIP_INVALID", lambda h: h._element.xpath(".//a:blip")[0].set(qn("r:embed"), "bad")),
        ):
            with self.subTest(code=code):
                d = Document(BytesIO(self.draft))
                mutate(d.sections[0].header)
                d.save(self.output)
                for source in (None, self.source):
                    audit = audit_document(self.output, source=source)
                    self.assertEqual(audit.status, 2)
                    self.assertTrue(
                        any(i.code == code and "/word/header" in i.message for i in audit.diagnostics),
                        audit.diagnostics,
                    )

    def test_count_scope_and_stale_source(self):
        plain = audit_document(self.output)
        self.assertFalse(plain.evidence["source_checked"])
        self.assertEqual(plain.evidence["objects"]["tables"], 1)
        checked = audit_document(self.output, source=self.source)
        self.assertEqual(checked.status, 0, checked.diagnostics)
        self.assertTrue(checked.evidence["source_checked"])
        self.assertEqual(checked.evidence["source_comparison"]["cover_blocks_checked"], 2)
        self.assertEqual(checked.evidence["objects"]["tables"], 0)
        self.assertEqual(checked.evidence["objects"]["images"], 0)
        self.assertEqual(checked.evidence["source_comparison"]["matched_chapters"], 2)
        src = Document(self.cover)
        src.tables[0].cell(1, 1).text = "Changed"
        src.save(self.cover)
        stale = audit_document(self.output, source=self.source)
        self.assertIn("DOCX_PROFILE_MISMATCH", {i.code for i in stale.diagnostics})
        self.assertEqual(self.output.read_bytes(), self.draft)
        self.assertEqual(run(self.source, output=self.output, force=True).status, 0)
        self.assertEqual(audit_document(self.output, source=self.source).status, 0)
