"""Source preparation and publication guards for external covers."""

import json
from hashlib import sha256
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.enum.dml import MSO_THEME_COLOR
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image
from report_support import ReportCase

from agentdocxkit.audit import audit_document
from agentdocxkit.ooxml.cover_import import prepend_cover
from agentdocxkit.ooxml.images import decode_image
from agentdocxkit.ooxml.xml import node
from agentdocxkit.pipeline import run
from agentdocxkit.preparation.document import prepare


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

    def test_cover_package_failures(self):
        self.save()
        with ZipFile(self.cover) as package:
            parts = {name: package.read(name) for name in package.namelist()}
        for name, data in (("word/document.xml", b"<broken"), ("word/styles.xml", None)):
            with self.subTest(part=name), ZipFile(self.cover, "w") as package:
                for key, content in parts.items():
                    if key != name:
                        package.writestr(key, content)
                    elif data is not None:
                        package.writestr(key, data)
            self.reject("COVER_DOCX_READ_FAILED")

    def test_generation_faults_preserve_output(self):
        self.save()
        self.output.write_bytes(b"original")
        for target, error, code in (
            ("ooxml.cover._inspect", TypeError("bug"), "INTERNAL_ERROR"),
            ("pipeline.render", RuntimeError("bug"), "INTERNAL_ERROR"),
            ("pipeline.render", ValueError("bug"), "INTERNAL_ERROR"),
            ("output.publish_staged", OSError("disk full"), "OUTPUT_FAILED"),
            ("rendering.document.prepend_cover", ValueError("late import"), "OUTPUT_FAILED"),
        ):
            with self.subTest(target=target, error=error), patch("agentdocxkit." + target, side_effect=error):
                status, _, raw = self.run_cli("build", "--force", "--format", "json")
                self.assertEqual(status, 1)
                self.assertEqual(json.loads(raw)["diagnostics"][-1]["code"], code)
                self.assertEqual(self.output.read_bytes(), b"original")
                self.assertFalse(list(self.root.glob(".adk-*.tmp")))

    def test_cover_defaults_and_layout_dependencies(self):
        doc = self.save()
        defaults = doc.styles.element.xpath("./w:docDefaults/w:pPrDefault/w:pPr")[0]
        defaults.append(node("pageBreakBefore"))
        doc.save(self.cover)
        self.reject("COVER_DOCX_PAGE_BREAK")
        doc.styles["Normal"].paragraph_format.page_break_before = False
        doc.settings.element.find(qn("w:defaultTabStop")).set(qn("w:val"), "1440")
        doc.save(self.cover)
        self.build()
        self.assertEqual(audit_document(self.output, source=self.source).status, 0)
        doc.paragraphs[0].add_run("\tvalue")
        doc.save(self.cover)
        self.reject("COVER_DOCX_UNSUPPORTED")
        doc = self.save()
        doc.element.insert(0, node("background", color="FF0000"))
        doc.save(self.cover)
        self.reject("COVER_DOCX_UNSUPPORTED")

    def test_readonly_preflight_and_reachable_styles(self):
        self.output.write_bytes(b"keep")
        for target in ("header", "style", "body"):
            doc = self.save()
            if target == "style":
                prop = doc.styles["Normal"].element.get_or_add_pPr()
            elif target == "header":
                prop = doc.sections[0].header.paragraphs[0]._p.get_or_add_pPr()
            else:
                prop = doc.paragraphs[0]._p.get_or_add_pPr()
            prop.append(node("jc", val="bogus") if target == "header" else node("ind", left="-12", hanging="-1"))
            doc.save(self.cover)
            self.reject("DOCX_ATTRIBUTE_INVALID")
            result = run(self.source, output=self.output, force=True)
            self.assertEqual(result.status, 2)
            self.assertEqual(self.output.read_bytes(), b"keep")

    def test_picture_in_cover_table(self):
        image = self.root / "cover.png"
        Image.new("RGB", (8, 8)).save(image)
        doc = Document()
        doc.add_table(1, 1).cell(0, 0).paragraphs[0].add_run().add_picture(str(image))
        doc.styles["Heading 4"].element.get_or_add_pPr().append(node("ind", left="invalid"))
        doc.save(self.cover)
        self.build()
        result = audit_document(self.output, source=self.source)
        self.assertEqual(result.status, 0, result.diagnostics)

    def test_truncated_jpeg(self):
        image = self.root / "logo.jpg"
        Image.new("RGB", (8, 8)).save(image)
        doc = Document()
        doc.add_picture(str(image))
        truncated = image.read_bytes()[:18]
        image.write_bytes(truncated)
        doc.part.related_parts[doc.element.xpath("//a:blip")[0].get(qn("r:embed"))]._blob = truncated
        doc.save(self.cover)
        self.reject("DOCX_IMAGE_INVALID")
        self.assertIn("DOCX_IMAGE_INVALID", [i.code for i in audit_document(self.cover).diagnostics])
        self.manifest('logo="logo.jpg"\ntitle="sample"')
        self.chapter.write_text("![test](logo.jpg)", encoding="utf8")
        result, _ = prepare(self.source)
        self.assertEqual([i.code for i in result.diagnostics].count("IMAGE_INVALID"), 2)

    def test_cover_text_and_invalid_page_break(self):
        doc = self.save()
        para = doc.paragraphs[0]
        para.runs[0]._r.append(OxmlElement("w:noBreakHyphen"))
        doc.save(self.cover)
        self.build()
        self.assertEqual(audit_document(self.output, source=self.source).status, 0)
        para._p.get_or_add_pPr().append(node("pageBreakBefore", val="bad"))
        doc.save(self.cover)
        self.reject("COVER_DOCX_READ_FAILED")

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

    def test_wide_header_table_is_rejected_before_import(self):
        d = self.save()
        d.sections[0].header.add_table(1, 64, 5000000)
        d.save(self.cover)
        self.reject("DOCX_TABLE_STRUCTURE")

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
            patch("agentdocxkit.ooxml.cover.Document", wraps=Document) as parse,
            patch("agentdocxkit.ooxml.package.decode_image", wraps=decode_image) as decode,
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
        with patch("agentdocxkit.ooxml.package.decode_image", wraps=decode_image) as decode:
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
        for target, code in ((self.cover, "OUTPUT_INPUT_CONFLICT"), (self.chapter, "OUTPUT_INPUT_CONFLICT")):
            result = run(self.source, output=target, force=True)
            self.assertEqual(result.status, 2)
            self.assertEqual(result.diagnostics[-1].code, code)
        self.assertEqual(before, {p: p.read_bytes() for p in self.root.iterdir()})
        audited = audit_document(self.output, source=self.source)
        self.assertNotEqual(audited.status, 0)
        self.assertIn("DOCX_PROFILE_MISMATCH", [i.code for i in audited.diagnostics])
        self.assertEqual(audited.evidence["profile"]["fingerprint"], prepare(self.source)[0].profile_fingerprint)

    def build_cover(self, profile=None):
        data = self.cover.read_bytes()
        result = run(self.source, profile=profile, output=self.output, force=True)
        self.assertEqual(result.status, 0, result.diagnostics)
        self.assertEqual(data, self.cover.read_bytes())
        return Document(self.output)

    def test_front_combinations_and_section_isolation(self):
        doc = self.save()
        section = doc.sections[0]
        section.different_first_page_header_footer = True
        doc.settings.odd_and_even_pages_header_footer = True
        variants = [prefix + kind for prefix in ("", "first_page_", "even_page_") for kind in ("header", "footer")]
        for variant in variants:
            getattr(section, variant).paragraphs[0].text = variant
        doc.save(self.cover)
        meta = '+++\ntitle="源稿标题"\n+++\n'
        (self.root / "front.md").write_text(meta + "摘要", encoding="utf8")
        layout = self.root / "layout.toml"
        for front, toc in ((False, False), (False, True), (True, False), (True, True)):
            with self.subTest(front=front, toc=toc):
                self.chapter.write_text(("" if front else meta) + "# 正文", encoding="utf8")
                self.write(
                    'schema_version=1\nsources=["main.md"]\n'
                    + ('front_sources=["front.md"]\n' if front else "")
                    + '[cover]\ndocx="封面.docx"'
                )
                layout.write_text(
                    f"schema_version=1\n[contents]\nenabled={str(toc).lower()}\n[footer]\nstart_page=7\npage_numbers={str(not front or toc).lower()}",
                    encoding="utf8",
                )
                result = self.build_cover(layout)
                self.assertEqual(len(result.sections), 3 if front or toc else 2)
                self.assertFalse(result.settings.odd_and_even_pages_header_footer)
                self.assertTrue(result.sections[0].different_first_page_header_footer)
                for variant in variants:
                    self.assertEqual(getattr(result.sections[0], variant).paragraphs[0].text, variant)
                    following = getattr(result.sections[1], variant)
                    self.assertFalse(following.is_linked_to_previous)
                    self.assertNotIn(variant, following.paragraphs[0].text)
                self.assertEqual(result.core_properties.title, "源稿标题")
                self.assertNotIn("源稿标题", [p.text for p in result.paragraphs])
                self.assertEqual("摘要" in [p.text for p in result.paragraphs], front)
                self.assertEqual("TOC " in result.element.xml, toc)
                self.assertEqual(
                    result.sections[-1]._sectPr.xpath("./w:pgNumType/@w:start"), ["7"] if not front or toc else []
                )
                self.assertEqual("PAGE " in result.sections[-1].footer._element.xml, not front or toc)
                self.assertEqual(result.element.xpath("//w:bookmarkStart/@w:name").count("_ADKBodyStart"), 1)
                audit = audit_document(self.output, source=self.source, profile=layout)
                self.assertEqual(audit.status, 0, audit.diagnostics)

    def test_style_list_and_bookmark_collisions(self):
        doc = Document()
        doc.styles["Normal"].font.name = "Georgia"
        p = doc.add_heading("封面标题", 1)
        p._p.append(node("bookmarkStart", id=1, name="_ADKBodyStart"))
        p._p.append(node("bookmarkEnd", id=1))
        doc.add_paragraph("第一项", "List Number")
        doc.add_table(1, 1).cell(0, 0).text = "表格"
        doc.save(self.cover)
        self.chapter.write_text("# 正文\n\n1. one\n2. two\n\n## 第二节\n\n1. three\n2. four", encoding="utf8")
        out = self.build_cover()
        self.assertNotEqual(out.styles["Normal"].font.name, "Georgia")
        self.assertEqual(out.paragraphs[0].style.base_style.font.name, "Georgia")
        self.assertEqual(out.paragraphs[0].style.element.xpath(".//w:outlineLvl/@w:val"), ["9"])
        self.assertTrue(out.tables[0].style.name.startswith("CoverStyle"))
        names = out.element.xpath("//w:bookmarkStart/@w:name")
        self.assertEqual(names.count("_ADKBodyStart"), 1)
        ids = out.element.xpath("//w:bookmarkStart/@w:id")
        self.assertEqual(len(set(ids)), len(ids))
        self.assertCountEqual(ids, out.element.xpath("//w:bookmarkEnd/@w:id"))
        num = out.paragraphs[1].style.element.xpath(".//w:numId/@w:val")[0]
        self.assertNotEqual(num, doc.styles["List Number"].element.xpath(".//w:numId/@w:val")[0])
        numbering = out.part.numbering_part.element
        abstract = numbering.xpath(f'./w:num[@w:numId="{num}"]/w:abstractNumId/@w:val')[0]
        self.assertEqual(
            numbering.xpath(f'./w:abstractNum[@w:abstractNumId="{abstract}"]//w:pStyle/@w:val'),
            [out.paragraphs[1].style.style_id],
        )
        lists = [p._p.xpath(".//w:numId/@w:val")[0] for p in out.paragraphs if p.text in ("one", "three")]
        self.assertEqual(len(set([num, *lists])), 3)
        for value in lists:
            self.assertEqual(numbering.xpath(f'./w:num[@w:numId="{value}"]//w:startOverride/@w:val'), ["1"])

    def test_part_local_images_and_theme(self):
        doc = Document()
        png = self.root / "a.png"
        Image.new("RGB", (5, 5), "red").save(png)
        doc.add_picture(str(png))
        doc.add_picture(str(png))
        Image.new("RGB", (5, 5), "blue").save(png)
        header = doc.sections[0].header
        header.paragraphs[0].add_run().add_picture(str(png))
        rid = doc.element.xpath("//a:blip/@r:embed")[0]
        ref = header._element.xpath(".//a:blip")[0]
        image = header.part.related_parts[ref.get(qn("r:embed"))]
        header.part.rels.add_relationship(RT.IMAGE, image, rid)
        ref.set(qn("r:embed"), rid)
        theme = doc.part.part_related_by(RT.THEME)
        theme._blob = theme.blob.replace(b"4F81BD", b"A32244").replace(b"Cambria", b"Georgia")
        doc.add_paragraph().add_run("Title").font.color.theme_color = MSO_THEME_COLOR.ACCENT_1
        doc.save(self.cover)
        out = self.build_cover()
        self.assertEqual(out.element.xpath("//w:color/@w:val"), ["A32244"])
        self.assertIn(
            "Georgia", out.styles.element.xpath('./w:style[starts-with(@w:styleId,"CoverStyle")]//w:rFonts/@w:ascii')
        )
        self.assertNotIn(b"A32244", out.part.part_related_by(RT.THEME).blob)
        h = out.sections[0].header
        self.assertEqual(h.part.related_parts[h._element.xpath(".//a:blip/@r:embed")[0]].blob, png.read_bytes())
        images = out.element.xpath("//a:blip/@r:embed")
        self.assertEqual(images, [images[0]] * 2)
        self.assertNotEqual(out.part.related_parts[images[0]].blob, png.read_bytes())
        self.assertEqual(len(set(out.element.xpath("//wp:docPr/@id") + h._element.xpath(".//wp:docPr/@id"))), 3)

    def test_bookmarks_and_picture_ids_across_stories(self):
        src = self.save()
        png = self.root / "image.png"
        Image.new("RGB", (5, 5), "red").save(png)
        section = src.sections[0]
        for story in (src, section.header, section.footer):
            p = story.paragraphs[0]
            p._p.append(node("bookmarkStart", id=1, name="_ADKBodyStart"))
            p.add_run().add_picture(str(png))
            p._p.append(node("bookmarkEnd", id=1))
        src.save(self.cover)
        self.chapter.write_text("![图](image.png)", encoding="utf8")
        out = self.build_cover()
        roots = (out.element.body, out.sections[0].header._element, out.sections[0].footer._element)
        for tag in ("wp:docPr", "pic:cNvPr"):
            ids = [e.get("id") for root in roots for e in root.iter(qn(tag))]
            self.assertEqual(len(ids), 4)
            self.assertEqual(len(set(ids)), 4)
        names, numbers = [], []
        for root in roots:
            names.extend(root.xpath(".//w:bookmarkStart/@w:name"))
            ids = root.xpath(".//w:bookmarkStart/@w:id")
            self.assertCountEqual(ids, root.xpath(".//w:bookmarkEnd/@w:id"))
            numbers.extend(ids)
        self.assertEqual(len(set(numbers)), len(numbers))
        self.assertEqual(sum(n.startswith("CoverMark") for n in names), 3)
        self.assertEqual(names.count("_ADKBodyStart"), 1)
        self.assertEqual(len(set(names)), len(names))

    def test_theme_language_matches_build_destination(self):
        d = self.save("Theme")
        d.settings.element.xpath("./w:themeFontLang")[0].set(qn("w:eastAsia"), "en-US")
        d.save(self.cover)
        layout = self.root / "lang.toml"
        layout.write_text('schema_version=1\n[typography]\neast_asia_language="en-US"', encoding="utf8")
        for output in (None, self.output):
            result = run(self.source, profile=layout, output=output)
            self.assertEqual(result.status, 0, result.diagnostics)
        result = audit_document(self.output, source=self.source, profile=layout)
        self.assertEqual(result.status, 0, result.diagnostics)
        self.reject("COVER_DOCX_UNSUPPORTED")
        # Matching language must not excuse a theme that is physically absent.
        d.part.drop_rel(next(r.rId for r in d.part.rels.values() if r.reltype == RT.THEME))
        d.save(self.cover)
        failed = run(self.source, profile=layout)
        self.assertEqual(failed.status, 2)
        self.assertIn("theme font", failed.diagnostics[0].message)

    def test_preflight_import_errors(self):
        for problem in ("Missing cover bookmark start", "Missing cover bookmark end", "Picture bullets", "abstractNum"):
            with self.subTest(problem=problem):
                d = self.save()
                if problem.startswith("Missing"):
                    tag = "bookmarkEnd" if problem == "Missing cover bookmark start" else "bookmarkStart"
                    d.sections[0].footer.paragraphs[0]._p.append(node(tag, id=1))
                else:
                    d.paragraphs[0]._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 1
                    nums = d.part.numbering_part.element
                    ref = nums.xpath('./w:num[@w:numId="1"]/w:abstractNumId')[0]
                    if problem == "abstractNum":
                        ref.set(qn("w:val"), "999")
                    else:
                        key = ref.get(qn("w:val"))
                        nums.xpath(f'./w:abstractNum[@w:abstractNumId="{key}"]/w:lvl')[0].append(
                            node("lvlPicBulletId", val=1)
                        )
                d.save(self.cover)
                issue = self.reject("COVER_DOCX_UNSUPPORTED").diagnostics[-1]
                self.assertIn(problem, issue.message)
                self.assertEqual(issue.location.path, self.cover)

    def test_import_failure_preserves_output(self):
        d = self.save()
        d.sections[0]._sectPr.append(node("pgNumType", start=2))
        d.save(self.cover)
        self.reject("COVER_DOCX_UNSUPPORTED")
        d = self.save()
        d.paragraphs[0]._p.style = "Missing"
        d.save(self.cover)
        self.output.write_bytes(b"keep")
        before = {p: p.read_bytes() for p in self.root.iterdir()}
        self.assertIn("Missing", self.reject("COVER_DOCX_UNSUPPORTED").diagnostics[-1].message)
        failed = run(self.source, output=self.output, force=True)
        self.assertEqual(failed.diagnostics[-1].code, "COVER_DOCX_UNSUPPORTED")
        self.assertEqual(before, {p: p.read_bytes() for p in self.root.iterdir()})
        self.save()
        before = {p: p.read_bytes() for p in self.root.iterdir()}
        with patch("agentdocxkit.rendering.document.prepend_cover", side_effect=ValueError("late failure")):
            failed = run(self.source, output=self.output, force=True)
        self.assertEqual(failed.diagnostics[-1].code, "OUTPUT_FAILED")
        self.assertEqual(before, {p: p.read_bytes() for p in self.root.iterdir()})

    def test_prepend_keeps_later_sections_and_source_snapshot(self):
        src = Document()
        src.add_paragraph("封面")
        src.sections[0].header.paragraphs[0].text = "Private"
        src.sections[0].footer.paragraphs[0].text = "Cover"
        before = src.element.xml, src.styles.element.xml
        out = Document()
        out.add_paragraph("First")
        out.sections[0].footer.paragraphs[0].text = "Report"
        out.add_section()
        out.add_paragraph("Second")
        out.add_section()
        out.sections[-1].header.is_linked_to_previous = False
        out.sections[-1].header.paragraphs[0].text = "Appendix"
        out.add_paragraph("Third")
        later = [s._sectPr.xml for s in list(out.sections)[1:]]
        prepend_cover(src, out)
        self.assertEqual((src.element.xml, src.styles.element.xml), before)
        self.assertEqual([s._sectPr.xml for s in list(out.sections)[2:]], later)
        self.assertEqual([s.footer.paragraphs[0].text for s in out.sections], ["Cover", "Report", "Report", "Report"])
        self.assertEqual([s.header.paragraphs[0].text for s in out.sections], ["Private", "", "", "Appendix"])
        boundary = out.paragraphs[1].paragraph_format
        self.assertIs(boundary.keep_with_next, False)
        self.assertIs(boundary.page_break_before, False)
