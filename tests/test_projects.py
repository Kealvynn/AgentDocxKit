import json
import shutil
from zipfile import ZipFile

from docx import Document
from lxml import etree
from report_support import COURSE, EXAMPLE, SINGLE_PROFILE, ReportCase, part, xpath


class ProjectsTests(ReportCase):
    def test_starter_expands_to_two_chapters_with_front_matter(self):
        shutil.copytree(EXAMPLE.parent / "starter", self.root, dirs_exist_ok=True)
        self.source = self.root / "report.toml"
        chapter = self.root / "chapters"
        (chapter / "01.md").write_text("# 方法\n\n指标见 [@tab:result]。", encoding="utf8")
        (chapter / "02.md").write_text(
            '# 结果\n\n| 指标 | 值 |\n| --- | --- |\n| A | 1 |\n\n{: id="tab:result", caption="实测" }',
            encoding="utf8",
        )
        (chapter / "00-abstract.md").write_text("# 摘要\n\n概述。", encoding="utf8")
        for file in (self.source, self.root / "layout.toml"):
            lines = file.read_text(encoding="utf8").splitlines()
            active = [
                line[2:] if line.startswith("# ") and ("=" in line or line.startswith("# [")) else line
                for line in lines
            ]
            text = "\n".join(active).replace('["chapters/01.md"]', '["chapters/01.md", "chapters/02.md"]')
            file.write_text(text, encoding="utf8")
        self.build()
        status, result = self.audit(None, "--source", str(self.source))
        self.assertEqual(status, 0, result)
        evidence = result["evidence"]
        self.assertEqual(evidence["source_comparison"]["matched_chapters"], 3)
        self.assertEqual(evidence["fields"]["REF"], 1)
        self.assertEqual(evidence["fields"]["TOC"], 1)
        self.assertEqual(evidence["styles"]["Normal"]["line_spacing_rule"], "exact")
        self.assertAlmostEqual(evidence["sections"][0]["left_cm"], 3, places=2)

    def test_course_fixture_has_native_chapter_breaks_and_body_page_restart(self):
        shutil.copytree(COURSE, self.root, dirs_exist_ok=True)
        self.source = self.root / "report.toml"
        chapter = self.root / "02-reconstruction.md"
        original = chapter.read_text(encoding="utf-8")
        chapter.write_text("{{page-break}}\n\n" + original, encoding="utf-8")
        xml = self.build()
        styles = part(self.output, "styles")
        self.assertEqual(xpath(styles, "//w:style[@w:styleId='Heading1']/w:pPr/w:jc/@w:val"), ["center"])
        self.assertEqual(xpath(styles, "//w:style[@w:styleId='Heading2']/w:pPr/w:jc/@w:val"), ["left"])
        self.assertTrue(xpath(styles, "//w:style[@w:styleId='Heading1']/w:pPr/w:pageBreakBefore"))
        self.assertFalse(xpath(xml, "//w:br[@w:type='page']"))
        self.assertEqual(xpath(xml, "//w:p[w:pPr/w:pStyle/@w:val='Heading1']/w:pPr/w:pageBreakBefore/@w:val"), ["0"])
        numbering = part(self.output, "numbering")
        self.assertEqual(
            xpath(numbering, "//w:abstractNum[w:lvl/w:pStyle/@w:val='Heading1']/w:lvl/w:lvlText/@w:val"),
            ["实验%1", "%2", "%2.%3"],
        )
        self.assertFalse(xpath(numbering, "//w:abstractNum[w:lvl/w:pStyle/@w:val='Heading1']//w:lvlRestart"))
        self.assertTrue(xpath(xml, "//w:instrText[contains(., 'TOC \\o \"1-1\"')]"))
        sections = xpath(xml, "//w:sectPr")
        self.assertEqual(len(sections), 3)
        self.assertFalse(xpath(sections[0], "./w:footerReference"))
        self.assertFalse(xpath(sections[1], "./w:footerReference"))
        self.assertEqual(xpath(sections[2], "./w:pgNumType/@w:start"), ["1"])
        paragraphs = Document(self.output).paragraphs
        roles = [p.style.name for p in paragraphs]
        self.assertLess(roles.index("ADK Cover Title"), roles.index("ADK Front Heading 1"))
        self.assertLess(roles.index("ADK Front Heading 1"), roles.index("ADK Contents Title"))
        self.assertLess(roles.index("ADK Contents Title"), roles.index("Heading 1"))
        self.assertIn("ADK Body Heading 1", roles)
        self.assertIn("ADK References Heading,1", " ".join(xpath(xml, "//w:instrText/text()")))
        self.assertFalse(xpath(xml, "//w:p[w:pPr/w:pStyle/@w:val='ADKReferencesHeading']/w:pPr/w:numPr"))

        # Word can materialize a blank footer in a front section on save.
        document = Document(self.output)
        document.sections[0].footer.paragraphs[0].text = ""
        document.save(self.output)
        status, result = self.audit(None, "--source", str(self.source))
        self.assertEqual((status, result["diagnostics"]), (0, []))
        self.assertEqual(result["evidence"]["sections"][-1]["start_page"], 1)

        end_section = document.add_section()
        end_section._sectPr.xpath("./w:pgNumType")[0].set(
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}start", "42"
        )
        document.add_paragraph()
        document.save(self.output)
        status, result = self.audit(None, "--source", str(self.source))
        self.assertEqual((status, result["diagnostics"]), (0, []))
        self.assertEqual(result["evidence"]["sections"][-1]["start_page"], 42)

    def test_outline_and_references_roles(self):
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        self.source = COURSE / "report.toml"
        self.build()
        for style, level in (("Normal", "0"), ("Heading 1", "9"), ("ADK References Heading", None)):
            with self.subTest(style=style):
                doc = Document(self.output)
                p = next(p for p in doc.paragraphs if p.style.name == style and p.text)
                if level is None:
                    p.style = "Normal"
                else:
                    node = OxmlElement("w:outlineLvl")
                    node.set(qn("w:val"), level)
                    p._p.get_or_add_pPr().append(node)
                changed = self.root / "changed.docx"
                doc.save(changed)
                self.assertEqual(self.audit(changed, "--source", str(self.source))[0], 2)

    def test_front_separators_and_toc_content(self):
        self.source = COURSE / "report.toml"
        self.build()
        doc = Document(self.output)
        fmt = doc.styles["TOC 2"].paragraph_format
        self.assertGreater(fmt.left_indent, 0)
        self.assertEqual(fmt.first_line_indent, 0)
        self.assertEqual(len(fmt.tab_stops), 1)
        next(p for p in doc.paragraphs if p.style.name == "ADK Cover Subtitle").insert_paragraph_before()
        toc = next(p for p in doc.paragraphs if p.text == "…")
        toc.insert_paragraph_before()
        doc.save(self.output)
        self.assertEqual(self.audit(None, "--source", str(self.source))[0], 0)
        toc.add_run("Unexpected text")
        doc.save(self.output)
        self.assertEqual(self.audit(None, "--source", str(self.source))[0], 2)

    def test_complete_example_and_reproducible_structure(self):
        self.write((EXAMPLE / "report.md").read_text(encoding="utf-8"))
        shutil.copyfile(EXAMPLE / "flow.png", self.root / "flow.png")
        xml = self.build("--profile", str(SINGLE_PROFILE))
        self.assertEqual(len(Document(self.output).tables), 2)
        self.assertEqual(xpath(xml, "//w:pgSz/@w:w | //w:pgSz/@w:h"), ["11906", "16838"])
        self.assertEqual(xpath(xml, "//w:pgMar/@w:left | //w:pgMar/@w:top"), ["1440", "1803"])
        self.assertEqual(len(xpath(xml, "//m:oMath")), 3)
        self.assertEqual(len(xpath(xml, "//w:drawing")), 1)
        self.assertTrue(xpath(xml, "//w:hyperlink/@w:anchor"))
        self.assertTrue(xpath(xml, "//w:trPr/w:tblHeader"))
        self.assertEqual(len(xpath(xml, "//w:trPr/w:cantSplit")), 4)
        self.assertEqual(len(xpath(xml, "//w:vMerge")), 2)
        self.assertIn("图 1", xpath(xml, "//w:t/text()"))
        self.assertIn("表 1", xpath(xml, "//w:t/text()"))
        self.assertIn("(1)", xpath(xml, "//w:t/text()"))
        self.assertIn("[1]", xpath(xml, "//w:t/text()"))
        for value in ("Figure", "Table", "Equation", "Listing", "Reference"):
            self.assertIn(f" SEQ {value} \\* ARABIC ", xpath(xml, "//w:instrText/text()"))
        self.assertEqual(xpath(part(self.output, "footer1"), "//w:instrText/text()"), [" PAGE \\* ARABIC "])
        names = xpath(xml, "//w:bookmarkStart/@w:name")
        self.assertEqual(len(names), len(set(names)))
        self.assertCountEqual(xpath(xml, "//w:bookmarkStart/@w:id"), xpath(xml, "//w:bookmarkEnd/@w:id"))
        for code in xpath(xml, '//w:instrText[starts-with(., " REF ")]/text()'):
            self.assertIn(code.split()[1], names)
        numbers = part(self.output, "numbering")
        headings = xpath(numbers, "//w:abstractNum[w:lvl/w:pStyle/@w:val='Heading1']")[0]
        self.assertEqual(xpath(headings, "./w:lvl/w:lvlText/@w:val"), ["%1、", "（%2）", "%3", "%3.%4", "%3.%4.%5"])
        self.assertFalse(xpath(headings, "./w:lvl/w:lvlRestart"))
        bib = xpath(part(self.output, "styles"), "//w:style[@w:styleId='ADKReferences']/w:rPr/w:sz/@w:val")
        self.assertEqual(bib, ["24"])
        with ZipFile(self.output) as archive:
            before = {name: archive.read(name) for name in archive.namelist() if name.startswith("word/")}
        self.build("--profile", str(SINGLE_PROFILE), "--force")
        with ZipFile(self.output) as archive:
            self.assertEqual(before, {name: archive.read(name) for name in before})

    def test_title_precedes_front_sources_and_contents(self):
        title = '+++\ntitle="主题"\nsubtitle="副题"\n+++\n'
        body = self.source
        self.source = self.root / "report.toml"
        for front, toc in ((True, False), (False, True), (True, True)):
            with self.subTest(front=front, toc=toc):
                body.write_text(("" if front else title) + "# 正文", encoding="utf-8")
                (self.root / "front.md").write_text(title + "# 摘要", encoding="utf-8")
                (self.root / "layout.toml").write_text(
                    "schema_version=1\n[contents]\nenabled=" + str(toc).lower(), encoding="utf-8"
                )
                self.write(
                    'schema_version=1\nsources=["技术报告.md"]\nprofile="layout.toml"\n'
                    + ('front_sources=["front.md"]' if front else "")
                )
                self.build("--force")
                doc = Document(self.output)
                self.assertEqual([p.text for p in doc.paragraphs[:3]], ["主题", "副题", "摘要" if front else "目录"])
                flags = ("--source", str(self.source))
                self.assertEqual(self.audit(None, *flags)[0], 0)
                doc.paragraphs[2]._p.addnext(doc.paragraphs[0]._p)
                doc.save(self.output)
                status, result = self.audit(None, *flags)
                self.assertEqual(status, 2)
                self.assertIn("DOCX_SOURCE_TITLE", [d["code"] for d in result["diagnostics"]])

    def test_draft_only_carries_source_metadata(self):
        self.write('+++\ntitle = "混排 Mixed"\n+++\n\n正文')
        self.build()
        with ZipFile(self.output) as archive:
            core = etree.fromstring(archive.read("docProps/core.xml"))
            self.assertEqual({etree.QName(item).localname for item in core}, {"title", "identifier"})
            self.assertNotIn("docProps/app.xml", archive.namelist())
            self.assertNotIn("docProps/thumbnail.jpeg", archive.namelist())
            rels = archive.read("_rels/.rels")
            self.assertNotIn(b"extended-properties", rels)
            self.assertNotIn(b"thumbnail", rels)
        props = Document(self.output).core_properties
        self.assertEqual(props.title, "混排 Mixed")
        status, result = self.audit(None, "--source", str(self.source))
        self.assertEqual(status, 0)
        self.assertEqual(
            props.identifier, "urn:agentdocxkit:profile:sha256:" + result["evidence"]["profile"]["fingerprint"]
        )

    def test_project_profile_and_explicit_table_overrides(self):
        profile = self.root / "profile.toml"
        profile.write_text(
            """schema_version=1
[page]
left_cm=2
[body]
first_line_chars=0
[headings]
numbering="decimal"
levels=[{size_pt=12}, {size_pt=12}, {size_pt=12}, {size_pt=12}, {size_pt=12}]
[tables]
merge_first_column=true
repeat_header=false
keep_together=true
[footer]
page_numbers=false
""",
            encoding="utf-8",
        )
        self.write("""# 报告

| Group | Value |
| --- | --- |
| A | 1 |
| | 2 |

{: merge_first_column=false, keep_together=false }
""")
        xml = self.build("--profile", str(profile))
        self.assertEqual(xpath(xml, "//w:pgMar/@w:left"), ["1134"])
        self.assertFalse(xpath(xml, "//w:vMerge | //w:tblHeader | //w:tbl//w:keepNext"))
        with ZipFile(self.output) as archive:
            self.assertNotIn("word/footer1.xml", archive.namelist())
        numbers = part(self.output, "numbering")
        self.assertEqual(xpath(numbers, "//w:abstractNum[w:lvl/w:pStyle/@w:val='Heading1']//w:sz/@w:val"), ["24"] * 5)

    def test_project_resolves_chapter_assets_links_and_layout_from_their_declarations(self):
        self.source = self.root / "报告.toml"
        self.write('schema_version=1\nsources=["章节/甲/摘要.md","章节/乙/实验.md"]\nprofile="式样.toml"\n')
        chapter = self.root / "章节"
        first = chapter / "甲" / "摘要.md"
        second = chapter / "乙" / "实验.md"
        for path in (first, second):
            path.parent.mkdir(parents=True)
        shutil.copyfile(EXAMPLE / "flow.png", first.parent / "地图.png")
        first.write_text(
            """+++
title="课题"
+++

# 摘要

{: number=false }

[实验](../乙/实验.md#结果)

![地图](地图.png)

{: id="fig:map", caption="地图来源 [@ref:paper]" }
""",
            encoding="utf-8",
        )
        second.write_text(
            """# 结果

见 [@fig:map]。

::: references
- {#ref:paper} 文献
:::
""",
            encoding="utf-8",
        )
        layout = self.root / "式样.toml"
        layout.write_text('schema_version=1\n[references]\nheading="项目文献"\n', encoding="utf-8")
        status, stderr, stdout = self.run_cli("check", "--format", "json")
        self.assertEqual((status, stderr), (0, ""))
        checked = json.loads(stdout)
        self.assertEqual(checked["sources"], [str(first), str(second)])
        self.assertEqual(checked["profile"]["path"], str(layout))
        self.assertEqual(len(checked["profile"]["fingerprint"]), 64)
        self.assertIsNone(checked["output"])
        override = self.root / "命令行.toml"
        override.write_text('schema_version=1\n[references]\nheading="覆盖标题"\n', encoding="utf-8")
        status, stderr, stdout = self.run_cli("build", "--profile", str(override), "--format", "json")
        self.assertEqual((status, stderr), (0, ""))
        result = json.loads(stdout)
        self.assertEqual(result["output"], str(self.output))
        self.assertEqual(result["profile"]["path"], str(override))
        self.assertNotEqual(result["profile"]["fingerprint"], checked["profile"]["fingerprint"])
        xml = part(self.output, "document")
        (anchor,) = xpath(xml, "//w:hyperlink/@w:anchor")
        self.assertIn(anchor, xpath(xml, "//w:p[w:r/w:t='结果']/w:bookmarkStart/@w:name"))
        self.assertIn("覆盖标题", xpath(xml, "//w:t/text()"))
        self.assertEqual(len(xpath(xml, "//w:drawing")), 1)

        second.write_text("# 结果\n\n缺少目标 [@fig:unknown]。\n", encoding="utf-8")
        status, stderr, stdout = self.run_cli("check", "--format", "json")
        self.assertEqual((status, stderr), (2, ""))
        issues = json.loads(stdout)["diagnostics"]
        self.assertEqual([issue["path"] for issue in issues], [str(first), str(second)])
        self.assertEqual([issue["line"] for issue in issues], [13, 3])
