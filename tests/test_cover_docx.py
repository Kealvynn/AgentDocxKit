"""Source preparation and publication guards for external covers."""

import json
from hashlib import sha256
from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image
from report_support import ReportCase

from agentdocxkit.audit import audit_document
from agentdocxkit.images import decode_image
from agentdocxkit.pipeline import prepare, run


class ExternalCoverTests(ReportCase):
    def setUp(self):
        super().setUp()
        self.chapter = self.root / "main.md"
        self.chapter.write_text('+++\ntitle="源稿标题"\n+++\n正文', encoding="utf8")
        self.source = self.root / "report.toml"
        self.cover = self.root / "封面.docx"
        self.manifest()

    def manifest(self, fields='docx="./封面.docx"'):
        self.write('schema_version=1\nsources=["main.md"]\n[cover]\n' + fields)

    def save(self, text="封面"):
        d = Document()
        d.add_paragraph(text)
        d.save(self.cover)
        return d

    def reject(self, code):
        result, ready = prepare(self.source)
        self.assertIsNone(ready, result)
        self.assertIn(code, [i.code for i in result.diagnostics])
        self.assertIsNone(result.profile_fingerprint)
        return result

    def test_exclusive_fields_and_input_failures(self):
        for extra in ('title=""', 'subtitle=""', "fields=[]", 'logo=""', 'logo_alt=""', "unknown=false"):
            self.manifest('docx="c.docx"\n' + extra)
            self.reject("PROJECT_INVALID")
        for value in ('""', '"  "', "42", '"a\\nb"'):
            self.manifest("docx=" + value)
            self.reject("PROJECT_INVALID")
        self.manifest('docx="main.md"')
        self.reject("COVER_DOCX_READ_FAILED")
        self.manifest()
        self.reject("COVER_DOCX_READ_FAILED")
        self.cover.write_bytes(b"bad zip")
        self.reject("COVER_DOCX_READ_FAILED")
        self.save("  ")
        self.reject("COVER_DOCX_EMPTY")

    def test_snapshot_cache_and_shared_image_failure(self):
        png = self.root / "logo.png"
        Image.new("RGB", (16, 16), "red").save(png)
        d = Document()
        d.add_picture(str(png))
        d.sections[0].header.paragraphs[0].add_run().add_picture(str(png))
        d.save(self.cover)
        data = self.cover.read_bytes()
        with (
            patch.object(Path, "read_bytes", autospec=True, return_value=data) as read,
            patch("agentdocxkit.cover_docx.Document", wraps=Document) as parse,
            patch("agentdocxkit.audit_package.decode_image", wraps=decode_image) as decode,
        ):
            result, ready = prepare(self.source)
        self.assertEqual(result.status, 0, result.diagnostics)
        read.assert_called_once_with(self.cover)
        parse.assert_called_once()
        decode.assert_called_once()
        self.assertEqual(ready.title, "源稿标题")
        self.assertEqual(ready.resources.cover_docx.digest, sha256(data).hexdigest())
        self.assertEqual(result.sources, (self.chapter,))
        d.part.related_parts[d.element.xpath("//a:blip")[0].get(qn("r:embed"))]._blob = b"not an image"
        d.save(self.cover)
        with patch("agentdocxkit.audit_package.decode_image", wraps=decode_image) as decode:
            issues = self.reject("DOCX_IMAGE_INVALID").diagnostics
        decode.assert_called_once()
        self.assertEqual(sum(i.code == "DOCX_IMAGE_INVALID" for i in issues), 2)
        self.assertEqual(len({i.message for i in issues}), 2)

    def test_fingerprint_contract(self):
        self.save()
        result, ready = prepare(self.source)
        payload = {"profile": result.effective_profile, "cover_sha256": sha256(self.cover.read_bytes()).hexdigest()}
        expected = sha256(json.dumps(payload, sort_keys=True).encode()).hexdigest()
        self.assertEqual(ready.profile_fingerprint, expected)
        self.cover.rename(self.root / "other.docx")
        self.manifest('docx="other.docx"')
        status, _, out = self.run_cli("check", "--format", "json", "--show-profile")
        self.assertEqual(status, 0, out)
        self.assertEqual(json.loads(out)["profile"]["fingerprint"], expected)
        self.cover = self.root / "other.docx"
        self.save("新版")
        self.assertNotEqual(prepare(self.source)[0].profile_fingerprint, expected)
        self.manifest('title="极简"')
        for entry in (self.source, self.chapter):
            result, _ = prepare(entry)
            old = sha256(json.dumps(result.effective_profile, sort_keys=True).encode()).hexdigest()
            self.assertEqual(result.profile_fingerprint, old)

    def test_collect_source_errors_and_locate_metadata(self):
        self.chapter.write_text('+++\ntitle="' + "t" * 256 + '"\n+++\n正文', encoding="utf8")
        result = self.reject("COVER_DOCX_READ_FAILED")
        title = next(i for i in result.diagnostics if i.code == "TITLE_TOO_LONG")
        self.assertEqual((title.location.path, title.location.line), (self.chapter, 1))
        self.chapter.write_text("正文", encoding="utf8")
        self.save()
        self.assertEqual(prepare(self.source)[1].title, "")

    def test_sections_and_effective_breaks(self):
        d = self.save()
        d.add_section()
        d.save(self.cover)
        self.reject("COVER_DOCX_SECTION")
        d = self.save()
        d.add_page_break()
        d.save(self.cover)
        self.reject("COVER_DOCX_PAGE_BREAK")
        d = self.save()
        d.styles["Normal"].paragraph_format.page_break_before = True
        d.save(self.cover)
        self.reject("COVER_DOCX_PAGE_BREAK")
        d.paragraphs[0].paragraph_format.page_break_before = False
        d.save(self.cover)
        self.assertEqual(prepare(self.source)[0].status, 0)

    def test_stories_and_unsupported_content(self):
        for tag in (
            "w:fldSimple",
            "w:fldChar",
            "w:instrText",
            "w:object",
            "wp:anchor",
            "w:hyperlink",
            "w:ins",
            "w:altChunk",
            "w:txbxContent",
        ):
            with self.subTest(tag=tag):
                d = self.save()
                p = d.sections[0].first_page_footer.paragraphs[0]
                p._p.append(OxmlElement(tag))
                d.save(self.cover)
                self.reject(
                    "COVER_DOCX_FIELD"
                    if tag in ("w:fldSimple", "w:fldChar", "w:instrText")
                    else "COVER_DOCX_UNSUPPORTED"
                )
        d = self.save()
        ref = OxmlElement("w:headerReference")
        ref.set(qn("r:id"), "missing")
        ref.set(qn("w:type"), "first")
        d.sections[0]._sectPr.insert(0, ref)
        d.save(self.cover)
        self.reject("COVER_DOCX_RELATIONSHIP")

    def test_table_only_and_invalid_header_table(self):
        d = Document()
        d.add_table(1, 1).cell(0, 0).text = "OK"
        t = d.sections[0].header.add_table(1, 1, 1000000)
        d.save(self.cover)
        self.assertEqual(prepare(self.source)[0].status, 0)
        t._tbl.remove(t._tbl.tblGrid)
        d.save(self.cover)
        self.reject("DOCX_TABLE_STRUCTURE")

    def test_publication_guard_and_source_audit(self):
        self.save()
        self.assertEqual(run(self.chapter, output=self.output).status, 0)
        before = {p: p.read_bytes() for p in self.root.iterdir()}
        for target, code in ((self.cover, "OUTPUT_INPUT_CONFLICT"), (self.output, "COVER_DOCX_PENDING")):
            result = run(self.source, output=target, force=True)
            self.assertEqual(result.status, 2)
            self.assertEqual(result.diagnostics[-1].code, code)
        self.assertEqual(before, {p: p.read_bytes() for p in self.root.iterdir()})
        audited = audit_document(self.output, source=self.source)
        self.assertNotEqual(audited.status, 0)
        self.assertIn("DOCX_PROFILE_MISMATCH", [i.code for i in audited.diagnostics])
        self.assertEqual(audited.evidence["profile"]["fingerprint"], prepare(self.source)[0].profile_fingerprint)
