"""Explicit integration test requiring desktop Word on Windows."""

import unittest
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from docx.oxml.ns import qn
from PIL import Image

from agentdocxkit.audit import audit_document
from agentdocxkit.domain.conventions import bookmark_name
from agentdocxkit.pipeline import run
from agentdocxkit.word.desktop import refresh_document


class WordRoundTrip(unittest.TestCase):
    def test_front_heading_and_repeated_image_captions(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            project = root / "report.toml"
            project.write_text(
                'schema_version=1\nfront_sources=["intro.md"]\nsources=["body.md"]\n'
                "[layout_checks]\ncaptions_same_page=true",
                encoding="utf8",
            )
            (root / "intro.md").write_text("# Preface\n\n{: toc=true }\n\nIntro", encoding="utf8")
            Image.new("RGB", (32, 16), "green").save(root / "a.png")
            (root / "body.md").write_text(
                '# First\n\n![A](a.png)\n\n{: caption="One", width_cm=3 }\n\n'
                '# Second\n\n![B](a.png)\n\n{: caption="Two", width_cm=4 }',
                encoding="utf8",
            )
            draft, review = root / "draft.docx", root / "review.docx"
            built = run(project, output=draft)
            self.assertEqual(built.status, 0, built.diagnostics)
            refreshed = refresh_document(draft, review)
            self.assertEqual(refreshed["status"], "passed", refreshed)
            result = audit_document(review, source=project, require_word=True)
            self.assertEqual(result.status, 0, (result.diagnostics, result.evidence))
            layout = result.evidence["word_layout"]
            self.assertEqual(layout["captions_checked"], 2)
            self.assertEqual([entry["title"] for entry in layout["front_headings"]], ["Preface"])
            self.assertEqual(len(layout["toc_entries"]), 3)
            self.assertEqual(len(set(Document(review).element.xpath("//wp:docPr/@id"))), 2)

    def test_table_boundary_math_scope_and_minimal_cover(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            project = root / "report.toml"
            manifest = (
                'schema_version=1\nsources=["a.md"]\n[cover]\ntitle="课程报告"\nlogo="logo.png"\n'
                'fields=[{label="姓名",value="甲"},{label="学号"}]'
            )
            project.write_text(manifest, encoding="utf8")
            Image.new("RGB", (64, 32), "teal").save(root / "logo.png")
            table = "|" + "a|" * 63 + "\n|" + "---|" * 63 + "\n|" + "b|" * 63
            (root / "a.md").write_text(
                "# 实验\n\n"
                + r"$\mathrm{\alpha}+\mathrm{CO_2}$ 与 $\sin x^2$ 和 $\sin(x+y)$"
                + "\n\n$$\n"
                + r"\sum_{i=1}^n (a_i+b_i)+c"
                + "\n$$\n\n"
                + table,
                encoding="utf8",
            )
            draft, review = root / "draft.docx", root / "review.docx"
            build = run(project, output=draft)
            self.assertEqual(build.status, 0, build.diagnostics)
            update = refresh_document(draft, review)
            self.assertEqual(update["status"], "passed", update)
            audit = audit_document(review, source=project, require_word=True)
            self.assertEqual(audit.status, 0, (audit.diagnostics, audit.evidence))
            doc = Document(review)
            self.assertEqual(len(doc.tables[0].rows[0].cells), 63)
            xml = doc.element
            self.assertIn("α", xml.xpath("//m:t/text()"))
            self.assertEqual(xml.xpath("//m:sSub/m:sub//m:t[.='2']/text()"), ["2"])
            self.assertEqual(xml.xpath("//m:func/m:e/m:sSup/m:sup//m:t/text()"), ["2"])
            self.assertIn("x+y", "".join(xml.xpath("//m:func/m:e//m:t/text()")))
            self.assertEqual(xml.xpath("//m:nary/m:e//m:sSub/m:sub//m:t/text()"), ["i", "i"])
            project.write_text(manifest.replace("甲", "乙"), encoding="utf8")
            changed = audit_document(review, source=project, require_word=True)
            self.assertEqual(changed.status, 2)
            self.assertIn("DOCX_COVER_CONTENT_MISMATCH", {i.code for i in changed.diagnostics})

    def test_external_cover_roundtrip(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            src = root / "report.toml"
            src.write_text('schema_version=1\nsources=["main.md"]\n[cover]\ndocx="cover.docx"', encoding="utf8")
            (root / "main.md").write_text("# Experiment\n\nBody", encoding="utf8")
            logo = root / "logo.png"
            Image.new("RGB", (64, 32), "teal").save(logo)
            cover = Document()
            cover.add_paragraph("Project")
            cover.add_picture(str(logo))
            cover.sections[0].header.paragraphs[0].add_run().add_picture(str(logo))
            cover.sections[0].footer.paragraphs[0].text = "Cover only"
            cover.add_table(1, 2).cell(0, 1).text = "Student"
            cover.save(root / "cover.docx")
            draft, review = root / "draft.docx", root / "review.docx"
            result = run(src, output=draft)
            self.assertEqual(result.status, 0, result.diagnostics)
            update = refresh_document(draft, review)
            self.assertEqual(update["status"], "passed", update)
            audit = audit_document(review, source=src, require_word=True)
            self.assertEqual(audit.status, 0, (audit.diagnostics, audit.evidence))
            self.assertEqual(audit.evidence["word_layout"]["body_start_page"], 2)
            self.assertEqual(audit.evidence["word_layout"]["section_start_pages"], [1, 2])
            d = Document(review)
            d.tables[0].cell(0, 1).text = "Replaced"
            d.save(review)
            tampered = audit_document(review, source=src)
            self.assertIn("DOCX_COVER_CONTENT_MISMATCH", {i.code for i in tampered.diagnostics})

            # No explicit break. Only Word can detect this overflow.
            for i in range(70):
                cover.add_paragraph(f"Line {i}")
            cover.save(root / "cover.docx")
            overflow = root / "overflow.docx"
            self.assertEqual(run(src, output=overflow).status, 0)
            audit = audit_document(overflow, source=src, require_word=True)
            self.assertEqual(audit.status, 2, audit.diagnostics)
            self.assertEqual(audit.evidence["structure_status"], "passed")
            layout = audit.evidence["word_layout"]
            self.assertGreater(layout["section_start_pages"][1], 2)
            self.assertEqual([issue["code"] for issue in layout["issues"]], ["WORD_COVER_PAGES"])

    def test_source_agreement_after_word_save(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            source = root / "report.toml"
            source.write_text(
                'schema_version=1\nsources=["a.md","b.md"]\n[cover]\ntitle="Report"\nlogo="small.png"', encoding="utf8"
            )
            Image.new("RGB", (60, 30), "navy").save(root / "small.png")
            (root / "a.md").write_text(
                "# First\n\n\u3000\n\n&nbsp;\n\n$x^{2}$\n\n| A | B |\n|---|---|\n\u3000| a\\|b | c |\xa0\n\n",
                encoding="utf8",
            )
            (root / "b.md").write_text(
                "# Second\n\n1. First\n\n   > Nested quote\n\n2. Next\n\n`   `\n\n~~~\n    indented\n~~~\n\n![small](small.png)\n\n{: width_cm=0.1 }",
                encoding="utf8",
            )
            draft, review = root / "draft.docx", root / "review.docx"
            result = run(source, output=draft)
            self.assertEqual(result.status, 0, result.diagnostics)
            self.assertEqual(audit_document(draft, source=source).status, 0)
            update = refresh_document(draft, review)
            self.assertEqual(update["status"], "passed", update)
            audit = audit_document(review, source=source, require_word=True)
            self.assertEqual(audit.status, 0, (audit.diagnostics, audit.evidence))
            doc = Document(review)
            quoted = next(p for p in doc.paragraphs if p.text == "Nested quote")
            self.assertEqual(quoted.style.name, "ADK Quote")
            self.assertGreater(quoted.paragraph_format.left_indent, 0)
            for p in [
                *(p for p in doc.paragraphs if p.text in ("First", "Next") and p.style.name == "ADK List"),
                doc.tables[1].cell(0, 0).paragraphs[0],
            ]:
                self.assertTrue(p._p.xpath('./w:bookmarkStart[starts-with(@w:name,"_ADKS")]'))
            self.assertEqual(doc.tables[0].cell(1, 0).text, "a|b")
            self.assertEqual(doc.tables[1].cell(0, 0).text, "    indented")
            self.assertEqual(len(doc.inline_shapes), 2)
            for shape in doc.inline_shapes:
                self.assertGreater(min(shape.width, shape.height), 0)
            self.assertLess(doc.inline_shapes[1].width, doc.inline_shapes[0].width)

    def test_targets_after_word_save(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            source = root / "draft.md"
            source.write_text(
                "# One\n\n[go](#two) [@code:a] [@code:b]\n\n"
                + "".join(f'~~~text\n{k}\n~~~\n\n{{: id="code:{k}", caption="{k}" }}\n\n' for k in "ab")
                + "# Two\n\n"
                + r"$\sum_{i=1}^{n} x_i$ $\vec{v}$ $\int xdx$ $\left(a+b\right)$"
                + "\n\n$$\nx^{a+b}\n$$",
                encoding="utf8",
            )
            draft, review = root / "draft.docx", root / "review.docx"
            self.assertEqual(run(source, output=draft).status, 0)

            def refresh(path):
                update = refresh_document(draft, path)
                self.assertEqual(update["status"], "passed", update)
                self.assertEqual(update["reference_fields"], 2)
                return audit_document(path, source=source, require_word=True)

            result = refresh(review)
            self.assertEqual(result.status, 0, (result.diagnostics, result.evidence))
            doc = Document(draft)
            ref = doc.sections[-1]._sectPr.find(qn("w:footerReference"))
            ref.set(qn("w:type"), "first")
            bad = root / "footer.docx"
            doc.save(bad)
            result = audit_document(bad, source=source, require_word=True)
            self.assertEqual(result.status, 2)
            self.assertIn("DOCX_BODY_PAGINATION", {d.code for d in result.diagnostics})
            layout = result.evidence["word_layout"]
            self.assertEqual(layout["status"], "failed", layout)
            self.assertIn("WORD_PAGE_FIELD_MISSING", {i["code"] for i in layout["issues"]})
            doc = Document(draft)
            a, b = [bookmark_name("code:" + k) for k in "ab"]
            marks = {x.get(qn("w:name")): x for x in doc.element.xpath("//w:bookmarkStart")}
            marks[a].set(qn("w:name"), b)
            marks[b].set(qn("w:name"), a)
            doc.element.xpath("//w:hyperlink")[0].set(qn("w:anchor"), a)
            doc.save(draft)
            changed = root / "changed.docx"
            result = refresh(changed)
            self.assertEqual(result.status, 2)
            self.assertTrue(
                {"DOCX_SOURCE_SEQUENCE_TARGET", "DOCX_SOURCE_LINK_TARGET"} <= {d.code for d in result.diagnostics},
                result.diagnostics,
            )
            self.assertNotEqual(
                Document(review).element.xpath("//w:p[.//w:t='go']//w:t/text()"),
                Document(changed).element.xpath("//w:p[.//w:t='go']//w:t/text()"),
            )

    def test_custom_reference_punctuation_after_refresh(self):
        root = Path(__file__).resolve().parents[2]
        source = root / "skills/agentdocxkit/assets/single-report/report.md"
        profile = root / "tests/fixtures/english-labels.toml"
        with TemporaryDirectory() as directory:
            draft, review = (Path(directory) / name for name in ("draft.docx", "review.docx"))
            self.assertEqual(run(source, output=draft, profile=profile).status, 0)
            update = refresh_document(draft, review)
            self.assertEqual(update["status"], "passed", update)
            result = audit_document(review, source=source, profile=profile)
            self.assertEqual(result.status, 0, result.diagnostics)
            self.assertIn("Source 1.", "".join(Document(review).element.xpath("//w:t/text()")))

    def test_reference_reorders_with_its_list_paragraph(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "report.md"
            source.write_text(
                "See [@ref:b].\n\n::: references\n- {#ref:a} First\n- {#ref:b} Second\n:::", encoding="utf8"
            )
            draft, review = root / "draft.docx", root / "review.docx"
            self.assertEqual(run(source, output=draft).status, 0)
            doc = Document(draft)
            self.assertEqual(doc.paragraphs[0].text, "See [2].")
            first, second = doc.paragraphs[-2:]
            first._p.addprevious(second._p)
            doc.save(draft)
            update = refresh_document(draft, review)
            self.assertEqual(update["status"], "passed", update)
            self.assertEqual(Document(review).paragraphs[0].text, "See [1].")

    def test_formula_toc_and_repeat_refresh(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "a.md"
            source.write_text(
                '# 能量 $x^2$\n\n见 [@eq:x]。\n\n$$\nx=1\n$$\n\n{: id="eq:x" }\n\n# 分析\n\n结论', encoding="utf8"
            )
            path = root / "draft.docx"
            self.assertEqual(run(source, output=path).status, 0)
            for name in ("first", "again"):
                target = root / (name + ".docx")
                update = refresh_document(path, target)
                self.assertEqual(update["status"], "passed", update)
                audit = audit_document(target, source=source, require_word=True)
                self.assertEqual(audit.status, 0, (audit.diagnostics, audit.evidence))
                self.assertEqual(audit.evidence["objects"]["equations"], 2)
                self.assertEqual(len(Document(target).element.xpath("//m:oMath")), 3)
                self.assertEqual(update["reference_fields"], 1)
                self.assertEqual(update["toc_page_references"], 2)
                self.assertEqual(update["other_page_references"], 0)
                self.assertGreaterEqual(update["pagination_passes"], 2)
                self.assertGreater(update["reference_updates"], update["reference_fields"])
                path = target

    def test_course_report(self):
        course = Path(__file__).resolve().parents[2] / "skills/agentdocxkit/assets/course-report"
        for name in ("report.toml", "external.toml"):
            with self.subTest(manifest=name):
                self._check_course_report(course / name)

    def _check_course_report(self, source):
        with TemporaryDirectory() as directory:
            draft, review = (Path(directory) / name for name in ("draft.docx", "review.docx"))
            built = run(source, output=draft)
            self.assertEqual(built.status, 0, built.diagnostics)
            update = refresh_document(draft, review)
            self.assertEqual(update["status"], "passed", update)
            self.assertEqual(update["tables_of_contents"], 1)
            self.assertEqual((update["sequence_fields"], update["reference_fields"]), (5, 7))
            for path in (draft, review):
                doc = Document(path)
                self.assertEqual(
                    doc.core_properties.identifier, "urn:agentdocxkit:profile:sha256:" + built.profile_fingerprint
                )
                self.assertNotEqual(doc.core_properties.author, "python-docx")
                self.assertNotEqual(doc.core_properties.comments, "generated by python-docx")
                self.assertEqual(
                    doc.settings.element.xpath("./w:compat/w:compatSetting[@w:name='compatibilityMode']/@w:val"), ["15"]
                )
                self.assertEqual(
                    doc.styles.element.xpath("./w:docDefaults/w:rPrDefault/w:rPr/w:lang/@w:eastAsia"), ["zh-CN"]
                )
                self.assertEqual(doc.settings.element.xpath("./w:themeFontLang/@w:eastAsia"), ["zh-CN"])
            digest = sha256(review.read_bytes()).digest()
            audit = audit_document(review, source=source, require_word=True)
            self.assertEqual(sha256(review.read_bytes()).digest(), digest)
            self.assertEqual(audit.status, 0, (audit.diagnostics, audit.evidence))
            layout = audit.evidence["word_layout"]
            self.assertEqual((audit.evidence["structure_status"], layout["status"]), ("passed", "passed"))
            self.assertEqual((layout["pages"], layout["body_start_page"]), (7, 4))
            if source.name == "external.toml":
                self.assertEqual(layout["section_start_pages"], [1, 2, 4])
                self.assertEqual(audit.evidence["source_comparison"]["cover_blocks_checked"], 3)
            self.assertEqual([item["display_page"] for item in layout["toc_entries"]], [1, 2, 4])
            headings = [h for h in layout["headings"] if h["level"] == 1]
            self.assertEqual([h["number"] for h in headings[:2]], ["实验一", "实验二"])
            self.assertEqual([h["display_page"] for h in headings], [1, 2, 3, 4])

            self.assertEqual((headings[2]["title"], headings[2]["toc"]), ("附录", False))

    def test_page_limit_failure_preserves_structure_and_word_evidence(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "report.toml"
            source.write_text(
                'schema_version=1\nsources=["a.md","b.md"]\n[layout_checks]\nmin_pages=1\nmax_pages=1',
                encoding="utf8",
            )
            for name in ("a", "b"):
                (root / f"{name}.md").write_text(f"# Chapter {name}\n\nBody {name}.", encoding="utf8")
            draft, review = root / "draft.docx", root / "review.docx"
            self.assertEqual(run(source, output=draft).status, 0)
            update = refresh_document(draft, review)
            self.assertEqual(update["status"], "passed", update)
            result = audit_document(review, source=source, require_word=True)
            self.assertEqual(result.status, 2)
            self.assertEqual(result.evidence["structure_status"], "passed")
            layout = result.evidence["word_layout"]
            self.assertEqual(result.evidence["layout_checks"]["max_pages"], 1)
            self.assertEqual(layout["status"], "failed")
            self.assertGreater(layout["pages"], 1)
            self.assertEqual(layout["pages"], update["pages"])
            self.assertEqual(
                layout["issues"],
                [{"code": "WORD_TOTAL_PAGES", "severity": "error", "actual": layout["pages"], "min": 1, "max": 1}],
            )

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

    def test_default_report_with_signed_coordinates(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "report.md"
            source.write_text("# 方法\n\n## 平移\n\n向量 $(−40,−20)$。\n\n# 结果\n\n## 检验\n\n完成。", encoding="utf8")
            draft, review = root / "draft.docx", root / "review.docx"
            self.assertEqual(run(source, output=draft).status, 0)
            refreshed = refresh_document(draft, review)
            self.assertEqual(refreshed["status"], "passed", refreshed)
            result = audit_document(review, source=source, require_word=True)
            self.assertEqual(result.status, 0, (result.diagnostics, result.evidence))
            layout = result.evidence["word_layout"]
            self.assertEqual(layout["body_start_page"], 2)
            self.assertEqual([entry["display_page"] for entry in layout["toc_entries"]], [1, 1, 2, 2])
            self.assertEqual([h["number"] for h in layout["headings"]], ["一、", "1", "二、", "1"])

    def test_heading_number_without_contents(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            source, draft = root / "report.md", root / "draft.docx"
            source.write_text("# Chapter\n\nBody\n\n## Appendix\n\n{: number=false }\n\nEnd", encoding="utf8")
            self.assertEqual(run(source, output=draft).status, 0)
            result = audit_document(draft, source=source, require_word=True)
            self.assertEqual(result.status, 0, result.evidence)
            self.assertFalse(result.evidence["word_layout"]["toc_entries"])
            doc = Document(draft)
            heading = next(p for p in doc.paragraphs if p.text == "Chapter")
            heading._p.pPr.numPr.numId.val = 0
            doc.save(draft)
            result = audit_document(draft, source=source, require_word=True)
            self.assertEqual(result.status, 2)
            self.assertIn("WORD_HEADING_NUMBER", [i["code"] for i in result.evidence["word_layout"]["issues"]])

    def test_continue_pages(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            source, profile = root / "a.md", root / "p.toml"
            source.write_text("# Heading\n\nText", encoding="utf8")
            profile.write_text("schema_version=1\n[contents]\nenabled=true\n[footer]\nstart_page=0", encoding="utf8")
            draft, review = root / "draft.docx", root / "review.docx"
            built = run(source, profile=profile, output=draft)
            self.assertEqual(built.status, 0, built.diagnostics)
            self.assertEqual(refresh_document(draft, review)["status"], "passed")
            result = audit_document(review, source=source, profile=profile, require_word=True)
            self.assertEqual(result.status, 0, (result.diagnostics, result.evidence))
            layout = result.evidence["word_layout"]
            self.assertEqual(layout["toc_entries"][0]["display_page"], 2)
            self.assertEqual(layout["body_start_page"], 2)

    def test_adjacent_tables_and_code_boxes(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "report.toml"
            source.write_text(
                'schema_version=1\nsources=["a.md","b.md"]\n[layout_checks]\ntable_splits=true', encoding="utf-8"
            )
            (root / "a.md").write_text("|a|b|\n|---|---|\n|1|2|\n", encoding="utf-8")
            (root / "b.md").write_text("|c|d|\n|---|---|\n|3|4|\n\n~~~\nalpha\n~~~\n\n~~~\nbeta\n~~~", encoding="utf-8")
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
    result = unittest.main(exit=False).result
    if not result.wasSuccessful() or result.skipped or not result.testsRun:
        raise SystemExit("All desktop Word integration tests must run and pass")
