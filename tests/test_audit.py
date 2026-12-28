import json
import shutil
from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.oxml import OxmlElement
from report_support import EXAMPLE, NS, ReportCase, xpath


class AuditTests(ReportCase):
    def test_header_bookmark_collides_with_body(self):
        doc = self.build_verified()
        mark = doc.element.xpath("//w:bookmarkStart/@w:name")[0]
        header = doc.sections[0].header.paragraphs[0]._p
        for tag in ("bookmarkStart", "bookmarkEnd"):
            element = OxmlElement("w:" + tag)
            element.set("{%s}id" % NS["w"], "42")
            if tag == "bookmarkStart":
                element.set("{%s}name" % NS["w"], mark.swapcase())
            header.append(element)
        doc.save(self.output)
        status, result = self.audit()
        self.assertEqual(status, 2)
        self.assertIn("DOCX_BOOKMARK_DUPLICATE", {d["code"] for d in result["diagnostics"]})

    def test_nested_list_roles(self):
        self.write("- item\n\n  continued\n\n  > > nested\n\n- > quoted\n\n> - inside")
        self.build()
        doc = Document(self.output)
        rows = [(p.text, p.style.name, bool(p._p.xpath("./w:pPr/w:numPr"))) for p in doc.paragraphs]
        self.assertEqual(
            rows,
            [
                ("item", "ADK List", True),
                ("continued", "ADK List", False),
                ("nested", "ADK Quote", False),
                ("", "ADK List", True),
                ("quoted", "ADK Quote", False),
                ("inside", "ADK Quote", True),
            ],
        )
        self.assertEqual(self.audit(None, "--source", str(self.source))[0], 0)
        doc.paragraphs[1].style = "ADK Quote"
        doc.save(self.output)
        self.assertEqual(self.audit(None, "--source", str(self.source))[0], 2)

    def test_audit_distinguishes_inherited_and_explicit_pagination(self):
        self.write("# 标题\n\n正文。")
        self.build()
        status, result = self.audit()
        self.assertEqual(status, 0)
        styles = result["evidence"]["styles"]
        self.assertNotIn("keep_together", styles["Normal"])
        self.assertIs(styles["Heading 1"]["keep_with_next"], True)

        profile = self.root / "layout.toml"
        profile.write_text("schema_version=1\n[body]\nkeep_together=true", encoding="utf8")
        self.build("--force", "--profile", str(profile))
        status, result = self.audit(None, "--source", str(self.source), "--profile", str(profile))
        self.assertEqual(status, 0)
        self.assertIs(result["evidence"]["styles"]["Normal"]["keep_together"], True)

        doc = Document(self.output)
        doc.styles["Normal"].paragraph_format.keep_together = False
        doc.save(self.output)
        status, result = self.audit()
        self.assertEqual(status, 0)
        self.assertIs(result["evidence"]["styles"]["Normal"]["keep_together"], False)

    def test_native_table_grid_and_split_attribute_are_audited(self):
        self.write("|a|b|\n|---|---|\n|x|y|")
        self.build()
        doc = Document(self.output)
        doc.element.xpath("//w:cantSplit")[0].set("{%s}val" % NS["w"], "1")
        column = doc.element.xpath("//w:gridCol")[0]
        column.getparent().remove(column)
        doc.save(self.output)
        status, result = self.audit()
        self.assertEqual(status, 2)
        self.assertEqual({d["code"] for d in result["diagnostics"]}, {"DOCX_TABLE_STRUCTURE", "DOCX_TABLE_SPLIT_VALUE"})

    def test_missing_objects_and_nested_text_fail_with_live_caption_fields(self):
        shutil.copyfile(EXAMPLE / "flow.png", self.root / "flow.png")
        self.write(
            'start\n\n|a|b|\n|---|---|\n|cell|2|\n\n{: id="tab:t", caption="caption"}\n\n'
            "![alt](flow.png)\n\n$$\nx=y\n$$\n\n- item\n  - nested\n\n> quoted\n\n"
            "~~~\n  code\n~~~\n\ninline $x$ and [@tab:t]\n\nend"
        )
        self.build()
        flags = ("--source", str(self.source))
        self.assertEqual(self.audit(None, *flags)[0], 0)
        original = self.output.read_bytes()
        for selector in (
            "//w:tbl[1]",
            "//w:tbl[2]",
            "//w:drawing",
            "(//m:oMath)[1]",
            "(//m:oMath)[2]",
            "//w:t[.='cell']",
            "//w:t[.='nested']",
            "//w:t[.='quoted']",
            "//w:t[.='caption']",
            "//w:t[.='  code']",
        ):
            with self.subTest(selector=selector):
                self.output.write_bytes(original)
                doc = Document(self.output)
                node = doc.element.xpath(selector)[0]
                node.getparent().remove(node)
                doc.save(self.output)
                status, result = self.audit(None, *flags)
                self.assertEqual(status, 2)
                self.assertIn("DOCX_SOURCE_CHAPTER_CONTENT", [d["code"] for d in result["diagnostics"]])
                self.assertEqual(result["evidence"]["source_comparison"]["matched_chapters"], 0)

    def test_reordered_tables_and_changed_code_indentation_fail(self):
        self.write("start\n\n|a|\n|---|\n|1|\n\n|a|\n|---|\n|2|\n\n~~~\n  pass\n~~~\n\nend")
        self.build()
        for change in ("order", "indent"):
            doc = Document(self.output)
            if change == "order":
                first, second, _ = doc.tables
                first._tbl.addprevious(second._tbl)
            else:
                doc.tables[-1].cell(0, 0).text = "pass"
            doc.save(self.output)
            self.assertEqual(self.audit(None, "--source", str(self.source))[0], 2)
            self.build("--force")

    def test_package_audit_checks_image_and_hyperlink_relationships(self):
        shutil.copyfile(EXAMPLE / "flow.png", self.root / "flow.png")
        self.write("![alt](flow.png)\n\n[site](https://example.org)")
        self.build()
        self.assertEqual(self.audit()[0], 0)
        original = self.output.read_bytes()
        for case in ("missing", "type", "link", "corrupt"):
            with self.subTest(case=case):
                self.output.write_bytes(original)
                doc = Document(self.output)
                picture = doc.element.xpath("//a:blip/@r:embed")[0]
                link = doc.element.xpath("//w:hyperlink/@r:id")[0]
                if case == "corrupt":
                    doc.part.related_parts[picture]._blob = b"broken"
                elif case == "type":
                    doc.part.rels[picture]._reltype = doc.part.rels[link].reltype
                else:
                    del doc.part.rels[link if case == "link" else picture]
                doc.save(self.output)
                status, result = self.audit()
                self.assertEqual(status, 2)
                code = "DOCX_IMAGE_INVALID" if case == "corrupt" else "DOCX_RELATIONSHIP_INVALID"
                self.assertIn(code, [d["code"] for d in result["diagnostics"]])

    def test_source_audit_detects_deleted_omitted_and_reordered_plain_chapters(self):
        self.source = self.root / "report.toml"
        self.source.write_text('schema_version=1\nsources=["a.md","b.md","c.md"]', encoding="utf-8")
        for name in ("a", "b", "c"):
            (self.root / (name + ".md")).write_text(f"Chapter {name} as plain prose.\n", encoding="utf-8")
        self.build()
        original = self.output.read_bytes()
        flags = ("--source", str(self.source))
        self.assertEqual(self.audit(None, *flags)[1]["evidence"]["source_comparison"]["matched_chapters"], 3)

        def problems():
            status, report = self.audit(None, *flags)
            self.assertEqual(status, 2)
            return {(issue["code"], Path(issue["path"]).name) for issue in report["diagnostics"]}

        for index in (0, 1, 3):
            document = Document(self.output)
            if index == 3:
                document.add_paragraph("extra")
            else:
                document.paragraphs[index].insert_paragraph_before("extra")
            document.save(self.output)
            self.assertIn("DOCX_SOURCE_CONTENT_OUTSIDE_CHAPTER", {code for code, _ in problems()})
            self.output.write_bytes(original)

        document = Document(self.output)
        first, second = document.paragraphs[:2]
        second._p.append(first._p.xpath("./w:bookmarkEnd")[-1])
        document.save(self.output)
        self.assertIn("DOCX_SOURCE_CHAPTER_ORDER", {code for code, _ in problems()})
        self.output.write_bytes(original)
        document = Document(self.output)
        erased = document.paragraphs[1]._p
        erased.getparent().remove(erased)
        document.save(self.output)
        self.assertIn(("DOCX_SOURCE_CHAPTER_MISSING", "b.md"), problems())

        self.output.write_bytes(original)
        document = Document(self.output)
        erased = document.paragraphs[1]._p
        for text in erased.xpath(".//w:t"):
            text.text = ""
        document.save(self.output)
        self.assertIn(("DOCX_SOURCE_CHAPTER_EMPTY", "b.md"), problems())

        self.output.write_bytes(original)
        document = Document(self.output)
        second, third = (p._p.xpath(".//w:t")[0] for p in document.paragraphs[1:])
        second.text, third.text = third.text, second.text
        document.save(self.output)
        self.assertTrue(
            {("DOCX_SOURCE_CHAPTER_CONTENT", "b.md"), ("DOCX_SOURCE_CHAPTER_CONTENT", "c.md")} <= problems()
        )

        self.output.write_bytes(original)
        document = Document(self.output)
        first, second, third = (p._p for p in document.paragraphs)
        second.addprevious(third)
        document.save(self.output)
        self.assertTrue({("DOCX_SOURCE_CHAPTER_ORDER", "b.md"), ("DOCX_SOURCE_CHAPTER_ORDER", "c.md")} <= problems())

        omitted = self.root / "short.toml"
        omitted.write_text('schema_version=1\nsources=["a.md","c.md"]', encoding="utf-8")
        project = self.source
        self.source = omitted
        self.build("--force")
        self.source = project
        self.assertIn(("DOCX_SOURCE_CHAPTER_MISSING", "b.md"), problems())

    def test_source_audit_requires_live_sequence_in_target_bookmark(self):
        self.write('See [@eq:one].\n\n$$\nx=1\n$$\n\n{: id="eq:one" }\n')
        self.build()
        original = self.output.read_bytes()
        for case in ("static", "moved", "wrong"):
            with self.subTest(case=case):
                self.output.write_bytes(original)
                document = Document(self.output)
                seq = document.element.xpath('.//w:instrText[contains(., " SEQ ")]')[0]
                paragraph = seq.getparent().getparent()
                if case == "wrong":
                    seq.text = seq.text.replace("公式", "表")
                elif case == "moved":
                    bound = paragraph.xpath("./w:bookmarkEnd")[0]
                    paragraph.append(bound)
                    field = paragraph.xpath('./w:r[w:fldChar/@w:fldCharType="end"]')[0]
                    begin = paragraph.xpath('./w:r[w:fldChar/@w:fldCharType="begin"]')[0]
                    begin.addprevious(bound)
                    self.assertIs(field.getparent(), paragraph)
                else:
                    for run in paragraph.xpath("./w:r[w:instrText or w:fldChar]"):
                        paragraph.remove(run)
                self.assertIn("1", paragraph.xpath(".//w:t/text()"))
                document.save(self.output)
                status, result = self.audit(None, "--source", str(self.source))
                self.assertEqual(status, 2)
                codes = {issue["code"] for issue in result["diagnostics"]}
                self.assertIn("DOCX_SOURCE_SEQUENCE_TARGET", codes)
                self.assertEqual("DOCX_SOURCE_SEQUENCE_COUNT" in codes, case != "moved")
                self.assertEqual(result["evidence"]["source_comparison"]["actual_refs"], 1)

    def test_source_audit_excludes_imports_and_symbol_only_additions(self):
        from docx.oxml import OxmlElement

        self.write("# Heading\n\nPlain text.\n")
        self.build()
        for tag in ("altChunk", "sym", "noBreakHyphen"):
            with self.subTest(tag=tag):
                doc = Document(self.output)
                if tag == "altChunk":
                    doc.paragraphs[0]._p.addnext(OxmlElement("w:altChunk"))
                else:
                    doc.add_paragraph().add_run()._r.append(OxmlElement("w:" + tag))
                changed = self.root / "changed.docx"
                doc.save(changed)
                self.assertEqual(self.audit(changed, "--source", str(self.source))[0], 2)

    def test_word_page_hint_in_inline_math(self):
        self.write("平移 $(50,30)$ 像素。")
        self.build()
        doc = Document(self.output)
        token = doc.element.xpath("//m:t")[0]
        token.addprevious(OxmlElement("w:lastRenderedPageBreak"))
        doc.save(self.output)
        self.assertEqual(self.audit(None, "--source", str(self.source))[0], 0)
        token.text = "9"
        doc.save(self.output)
        self.assertEqual(self.audit(None, "--source", str(self.source))[0], 2)

    def test_word_math_normalization_is_narrow(self):
        self.write("设 $\\ell+x$ 为结果。")
        self.build()
        doc = Document(self.output)
        node = next(t for t in doc.element.xpath("//m:t") if "ℓ" in t.text)
        for letter, status in (("l", 0), ("I", 2)):
            node.text = letter
            doc.save(self.output)
            self.assertEqual(self.audit(None, "--source", str(self.source))[0], status)

    def test_document_audit_reads_the_written_layout_and_fields(self):
        self.write((EXAMPLE / "report.md").read_text(encoding="utf-8"))
        shutil.copyfile(EXAMPLE / "flow.png", self.root / "flow.png")
        profile = self.root / "assignment.toml"
        profile.write_text(
            'schema_version=1\n[page]\nleft_cm=2\n[typography]\nfont="Times New Roman"\n'
            'east_asia_font="宋体"\n[body]\nsize_pt=11\nline_spacing_rule="exact"\nline_spacing=20\n'
            '[title]\nline_spacing_rule="at_least"\nline_spacing=28\n[code_caption]\nposition="below"\n'
            'number_pattern="Listing {n}"\n[footer]\npage_numbers=true\n',
            encoding="utf-8",
        )
        self.build()
        status, result = self.audit()
        self.assertEqual((status, result["evidence"]["styles"]["Normal"]["line_spacing"]), (0, 1.5))
        status, _, output = self.run_cli("check", "--profile", str(profile), "--format", "json", "--show-profile")
        self.assertEqual(status, 0)
        effective = json.loads(output)["profile"]["effective"]
        self.assertEqual((effective["body"]["line_spacing"], effective["page"]["right_cm"]), (20, 3.18))
        xml = self.build("--profile", str(profile), "--force")
        self.assertTrue(
            xpath(
                xml,
                "//w:tbl[w:tblPr/w:tblStyle/@w:val='ADKCodeTable']"
                "/following-sibling::*[1][w:pPr/w:pStyle/@w:val='ADKCodeCaption']",
            )
        )
        self.assertIn("Listing 1", xpath(xml, "//w:t/text()"))
        status, result = self.audit()
        self.assertEqual((status, result["diagnostics"]), (0, []))
        evidence = result["evidence"]
        self.assertAlmostEqual(evidence["sections"][0]["left_cm"], 2, places=2)
        normal = evidence["styles"]["Normal"]
        self.assertEqual((normal["font"], normal["east_asia_font"], normal["size_pt"]), ("Times New Roman", "宋体", 11))
        self.assertEqual((normal["line_spacing_rule"], normal["line_spacing"]), ("exact", 20))
        self.assertEqual(evidence["styles"]["Title"]["line_spacing_rule"], "at_least")
        self.assertEqual(evidence["styles"]["ADK Equation"]["line_spacing_rule"], "at_least")
        self.assertEqual(evidence["fields"], {"PAGE": 1, "REF": 8, "SEQ": 4})
        self.assertEqual(evidence["sequences"]["代码"], 1)
        self.assertEqual(evidence["objects"], {"images": 1, "tables": 1, "equations": 3, "code_blocks": 1})

    def test_invalid_docx_references_and_field_boundaries_are_reported(self):
        self.write('# 标题\n\n参见 [@code:sample]。\n\n```text\nfoo\n```\n\n{: id="code:sample", caption="示例" }\n')
        self.build()
        document = Document(self.output)
        x = document.element
        ref = x.xpath('.//w:instrText[starts-with(., " REF ")]')[0]
        target = ref.text.split()[1]
        bookmark = x.xpath(f'.//w:bookmarkStart[@w:name="{target}"]')[0]
        bookmark.getparent().remove(bookmark)
        end = x.xpath('.//w:fldChar[@w:fldCharType="end"]')[0]
        end.getparent().remove(end)
        document.save(self.output)
        status, result = self.audit()
        self.assertEqual(status, 2)
        self.assertEqual(
            {issue["code"] for issue in result["diagnostics"]},
            {"DOCX_BOOKMARK_INVALID", "DOCX_FIELD_INVALID", "DOCX_REF_UNRESOLVED"},
        )

    def test_source_audit_detects_static_replacement_and_swapped_targets(self):
        self.write(
            "# 标题\n\n见 [@code:first] 和 [@code:second]。\n\n"
            "~~~text\nfirst\n~~~\n\n"
            '{: id="code:first", caption="第一段" }\n\n'
            "~~~text\nsecond\n~~~\n\n"
            '{: id="code:second", caption="第二段" }\n'
        )
        self.build()
        flags = ("--source", str(self.source))
        status, report = self.audit(None, *flags)
        self.assertEqual(status, 0)
        self.assertEqual(report["evidence"]["source_comparison"]["expected_refs"], 2)

        document = Document(self.output)
        styles = './/w:instrText[contains(., " REF ")]'
        first, second = document.element.xpath(styles)
        first.text, second.text = second.text, first.text
        document.save(self.output)
        status, report = self.audit(None, *flags)
        self.assertEqual(status, 2)
        issues = report["diagnostics"]
        self.assertEqual([(issue["code"], issue["line"]) for issue in issues], [("DOCX_SOURCE_REF_ORDER", 3)])

        document = Document(self.output)
        paragraph = document.paragraphs[1]
        paragraph.text = paragraph.text
        document.save(self.output)
        self.assertEqual(self.audit()[0], 0)
        status, report = self.audit(None, *flags)
        self.assertEqual(status, 2)
        self.assertEqual(report["evidence"]["source_comparison"]["actual_refs"], 0)
        self.assertEqual(
            [issue["code"] for issue in report["diagnostics"]],
            ["DOCX_SOURCE_REF_MISSING"] * 2 + ["DOCX_SOURCE_CHAPTER_CONTENT"],
        )
        self.assertIn("code:first", report["diagnostics"][0]["message"])

    def test_profile_mismatch_even_when_only_margins_change(self):
        self.write("正文")
        profile = self.root / "layout.toml"
        profile.write_text("schema_version=1\n[page]\nleft_cm=2", encoding="utf-8")
        self.build("--profile", str(profile))
        flags = ("--source", str(self.source))
        status, report = self.audit(None, *flags)
        self.assertEqual(status, 2)
        self.assertIn("DOCX_PROFILE_MISMATCH", [d["code"] for d in report["diagnostics"]])
        status, report = self.audit(None, *flags, "--profile", str(profile))
        self.assertEqual(status, 0)
        evidence = report["evidence"]["profile"]
        self.assertEqual(evidence["fingerprint"], evidence["build_fingerprint"])
        doc = Document(self.output)
        doc.core_properties.identifier = ""
        doc.save(self.output)
        status, report = self.audit(None, *flags)
        self.assertEqual(status, 2)
        self.assertIn("DOCX_BODY_PAGE_SETUP", [d["code"] for d in report["diagnostics"]])
        flags += ("--profile", str(profile))
        status, report = self.audit(None, *flags)
        self.assertEqual(status, 2)
        self.assertEqual(report["evidence"]["structure_status"], "failed")
        self.assertIsNone(report["evidence"]["profile"]["build_fingerprint"])
        self.assertEqual([item["code"] for item in report["diagnostics"]], ["DOCX_PROFILE_MISSING"])
        with patch("agentdocxkit.audit.inspect_layout", return_value={"status": "skipped", "reason": "test"}):
            status, report = self.audit(None, *flags, "--require-word")
        self.assertEqual(status, 2)
        self.assertIn("DOCX_PROFILE_MISSING", [item["code"] for item in report["diagnostics"]])

    def test_heading_style_drift_and_missing_body_anchor(self):
        self.write("# Main\n\n## Chapter")
        for style in ("Heading 3", "Normal", None):
            self.build("--force")
            doc = Document(self.output)
            if style:
                doc.paragraphs[1].style = style
                code = "DOCX_SOURCE_CHAPTER_CONTENT"
            else:
                mark = doc.element.body.xpath('.//w:bookmarkStart[@w:name="_ADKBodyStart"]')[0]
                mark.getparent().remove(mark.getnext())
                mark.getparent().remove(mark)
                code = "DOCX_BODY_START_MISSING"
            doc.save(self.output)
            status, report = self.audit(None, "--source", str(self.source))
            self.assertEqual(status, 2, style)
            self.assertIn(code, [item["code"] for item in report["diagnostics"]])

    def test_strict_source_review_blocks_placeholders_even_with_word_pass(self):
        self.write("![待补图]()")
        self.build()
        flags = ("--source", str(self.source))
        self.assertEqual(self.audit(None, *flags)[0], 0)
        with patch(
            "agentdocxkit.audit.inspect_layout", return_value={"headings": [], "status": "passed", "issues": []}
        ):
            status, result = self.audit(None, *flags, "--require-word")
        self.assertEqual(status, 2)
        self.assertEqual(result["evidence"]["structure_status"], "passed")
        self.assertEqual(result["diagnostics"][0]["severity"], "error")

    def test_source_review_warns_without_blocking_draft_build(self):
        self.write("# 标题\n\n参见 [1, 2]、`a[0]` 和 [3](https://example.com)。\n\n![待补图]()\n")
        checked = self.run_cli("check", "--format", "json")
        built = self.run_cli("build", "--format", "json")
        for status, _, output in (checked, built):
            self.assertEqual(status, 0)
            self.assertEqual(
                [(issue["code"], issue["severity"], issue["line"]) for issue in json.loads(output)["diagnostics"]],
                [("LITERAL_CITATION", "warning", 3), ("FIGURE_PLACEHOLDER", "warning", 5)],
            )
        self.assertTrue(self.output.exists())

    def test_source_audit_rejects_unknown_profile_prefix(self):
        self.write("旧文档")
        self.build()
        doc = Document(self.output)
        digest = doc.core_properties.identifier.rsplit(":", 1)[1]
        doc.core_properties.identifier = "urn:agentdockit:profile:sha256:" + digest
        doc.save(self.output)
        self.assertEqual(self.audit()[0], 0)
        status, result = self.audit(None, "--source", str(self.source))
        self.assertEqual(status, 2)
        self.assertIsNone(result["evidence"]["profile"]["build_fingerprint"])
        self.assertIn("DOCX_PROFILE_MISSING", [issue["code"] for issue in result["diagnostics"]])

    def test_math_minus_survives_word_normalization_but_not_sign_loss(self):
        self.write("平移 $(−40,−20)$。")
        self.build()
        for replacement, expected in (("-", 0), ("", 2)):
            doc = Document(self.output)
            for token in doc._element.xpath("//m:t"):
                token.text = token.text.replace("−", replacement).replace("-", replacement)
            doc.save(self.output)
            status, _ = self.audit(None, "--source", str(self.source))
            self.assertEqual(status, expected)
