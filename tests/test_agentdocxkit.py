import json
import shutil
import subprocess
import sys
import unittest
from contextlib import redirect_stderr, redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from lxml import etree

from agentdocxkit.cli import main
from agentdocxkit.diagnostics import InputError
from agentdocxkit.images import _read_image
from agentdocxkit.math import MathError, latex_to_omml
from agentdocxkit.parser import parse_manuscript
from agentdocxkit.profiles import configuration_fields, load_profile
from agentdocxkit.word_layout import refresh_document

ROOT = Path(__file__).resolve().parents[1]
EXAMPLE = ROOT / "skills" / "agentdocxkit" / "assets" / "single-report"
COURSE = ROOT / "skills" / "agentdocxkit" / "assets" / "course-report"
SINGLE_PROFILE = EXAMPLE / "layout.toml"
ENGLISH_PROFILE = ROOT / "tests/fixtures/english-labels.toml"
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def xpath(xml, expression):
    return xml.xpath(expression, namespaces=NS)


def part(path, name):
    with ZipFile(path) as archive:
        return etree.fromstring(archive.read(f"word/{name}.xml"))


class CliTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name).resolve()
        self.source = self.root / "技术报告.md"
        self.output = self.root / "技术报告.docx"

    def write(self, source):
        self.source.write_text(source, encoding="utf-8-sig")

    def run_cli(self, command, *flags):
        arguments = [command, str(self.source), *flags]
        if command == "build":
            arguments += ["-o", str(self.output)]
        with redirect_stderr(StringIO()) as errors, redirect_stdout(StringIO()) as output:
            status = main(arguments)
        return status, errors.getvalue(), output.getvalue()

    def build(self, *flags):
        status, errors, _ = self.run_cli("build", *flags)
        self.assertEqual(status, 0, errors)
        return part(self.output, "document")

    def audit(self, path=None, *flags):
        with redirect_stdout(StringIO()) as output:
            status = main(["audit", str(path or self.output), "--format", "json", *flags])
        return status, json.loads(output.getvalue())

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

    def test_adjacent_tables_across_chapters_and_code_boxes_are_separated(self):
        self.write("|a|b|\n|---|---|\n|1|2|\n")
        (self.root / "second.md").write_text(
            "|c|d|e|\n|---|---|---|\n|3|4|5|\n\n~~~\nalpha\n~~~\n\n~~~\nbeta\n~~~", encoding="utf-8"
        )
        self.source = self.root / "project.toml"
        self.write('schema_version=1\nsources=["技术报告.md","second.md"]')
        profile = self.root / "style.toml"
        for split, value in (("true", "off"), ("false", "on")):
            profile.write_text(f"schema_version=1\n[tables]\nsplit_rows={split}", encoding="utf-8")
            xml = self.build("--profile", str(profile), "--force")
            self.assertEqual(xpath(xml, "//w:cantSplit/@w:val"), [value] * 4)
            self.assertEqual(len(xpath(xml, "//w:tbl")), 4)
            self.assertEqual(len(xpath(xml, "//w:tbl/following-sibling::*[1][self::w:p]")), 3)
            self.assertEqual(self.audit(None, "--source", str(self.source), "--profile", str(profile))[0], 0)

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

    def test_word_table_count_requires_all_body_tables(self):
        self.write("|a|\n|---|\n|1|\n\n|b|\n|---|\n|2|")
        self.source = self.root / "report.toml"
        self.write('schema_version=1\nsources=["技术报告.md"]\n[layout_checks]\ntable_splits=true')
        self.build()
        layout = {"headings": [], "status": "passed", "tables_checked": 1, "issues": []}
        with patch("agentdocxkit.audit.inspect_layout", return_value=layout):
            status, result = self.audit(None, "--source", str(self.source), "--require-word")
        self.assertEqual(status, 2)
        self.assertEqual(result["evidence"]["word_layout"]["issues"][0]["code"], "WORD_TABLE_COUNT")

    def test_invalid_containers_depth_and_word_limits_fail_before_build(self):
        for source, reason in [
            (">", "引用块不能为空"),
            ("-", "列表项不能为空"),
            ("#", "标题不能为空"),
            ("> " * 22 + "GONE\n\nEND", "嵌套过深"),
            ("- " + "> " * 21 + "x", "嵌套过深"),
            ('+++\ntitle="' + "t" * 256 + '"\n+++\nbody', "255"),
            ("|a|b|\n|---|---|\n|x|y|\n\n{: widths_cm=[0.00001,3]}", "twip"),
        ]:
            with self.subTest(source=source):
                self.write(source)
                for operation in ("check", "build"):
                    status, errors, _ = self.run_cli(operation)
                    self.assertEqual(status, 2)
                    self.assertIn(reason, errors)
                self.assertFalse(self.output.exists())
        self.write('+++\ntitle="' + "t" * 255 + '"\n+++\n~~~\n' + "> " * 22 + "literal\n~~~")
        self.build()
        self.assertEqual(self.audit(None, "--source", str(self.source))[0], 0)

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
                    seq.text = seq.text.replace("Equation", "Table")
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

    def test_ordered_list_overrides_are_scoped_to_each_instance_and_level(self):
        self.source = self.root / "report.toml"
        self.source.write_text('schema_version=1\nsources=["a.md","b.md"]', encoding="utf-8")
        (self.root / "a.md").write_text(
            "# A\n\n1. outer\n\n   3. nested\n   4. nested next\n2. outer next\n", encoding="utf-8"
        )
        (self.root / "b.md").write_text(
            "# B\n\n1. second\n2. second next\n\n---\n\n7. restart at seven\n", encoding="utf-8"
        )
        xml = self.build()
        numbers = part(self.output, "numbering")
        headings = xpath(xml, "//w:p[w:pPr/w:pStyle/@w:val='Heading1']/w:pPr/w:numPr/w:numId/@w:val")
        self.assertEqual(len(set(headings)), 1)
        self.assertFalse(xpath(numbers, f'//w:num[@w:numId="{headings[0]}"]/w:lvlOverride'))
        pairs = [("outer", "0", "1"), ("nested", "1", "3"), ("second", "0", "1"), ("restart at seven", "0", "7")]
        for text, depth, start in pairs:
            (num,) = xpath(xml, f'//w:p[w:r/w:t="{text}"]/w:pPr/w:numPr/w:numId/@w:val')
            self.assertEqual(
                xpath(numbers, f'//w:num[@w:numId="{num}"]/w:lvlOverride[@w:ilvl="{depth}"]/w:startOverride/@w:val'),
                [start],
            )

    def test_missing_chapter_keeps_independent_syntax_diagnostics(self):
        self.source = self.root / "report.toml"
        self.source.write_text('schema_version=1\nsources=["missing.md","broken.md","c.md"]', encoding="utf-8")
        (self.root / "broken.md").write_text("$$\nx=1\n", encoding="utf-8")
        (self.root / "c.md").write_text("See [@eq:absent].\n", encoding="utf-8")
        status, _, output = self.run_cli("check", "--format", "json")
        self.assertEqual(status, 1)
        issues = json.loads(output)["diagnostics"]
        self.assertEqual([Path(issue["path"]).name for issue in issues], ["missing.md", "broken.md"])
        (self.root / "missing.md").write_text("First chapter.\n", encoding="utf-8")
        (self.root / "broken.md").write_text("Second chapter.\n", encoding="utf-8")
        status, _, output = self.run_cli("check", "--format", "json")
        self.assertEqual(status, 2)
        self.assertEqual([i["code"] for i in json.loads(output)["diagnostics"]], ["REFERENCE_NOT_FOUND"])

    def test_cover_and_figures_share_decode_and_keep_reference_locations(self):
        self.source = self.root / "report.toml"
        self.source.write_text(
            'schema_version=1\nsources=["a.md","sub/b.md"]\n[cover]\ntitle="Cover"\nlogo="./image.png"\n',
            encoding="utf-8",
        )
        (self.root / "sub").mkdir()
        (self.root / "a.md").write_text("![Figure](image.png)\n", encoding="utf-8")
        (self.root / "sub/b.md").write_text("![Figure](../image.png)\n", encoding="utf-8")
        image = self.root / "image.png"
        shutil.copyfile(EXAMPLE / "flow.png", image)
        with patch("agentdocxkit.images._read_image", wraps=_read_image) as decode:
            self.assertEqual(self.run_cli("check")[0], 0)
            decode.assert_called_once_with(image)
        image.write_bytes(image.read_bytes()[:80])
        with patch("agentdocxkit.images._read_image", wraps=_read_image) as decode:
            status, _, output = self.run_cli("check", "--format", "json")
            decode.assert_called_once_with(image)
        self.assertEqual(status, 2)
        issues = json.loads(output)["diagnostics"]
        self.assertEqual({i["code"] for i in issues}, {"IMAGE_INVALID"})
        self.assertEqual({Path(i["path"]).name for i in issues}, {"report.toml", "a.md", "b.md"})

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

    def test_word_math_normalization_is_narrow(self):
        self.write("设 $\\ell+x$ 为结果。")
        self.build()
        doc = Document(self.output)
        node = next(t for t in doc.element.xpath("//m:t") if "ℓ" in t.text)
        for letter, status in (("l", 0), ("I", 2)):
            node.text = letter
            doc.save(self.output)
            self.assertEqual(self.audit(None, "--source", str(self.source))[0], status)

    def test_image_destinations_and_alt_extensions_fail_explicitly(self):
        for dest in ("file:/a.png", "javascript:foo", "vbscript:foo"):
            self.write(f"![alt]({dest})")
            self.assertEqual(self.run_cli("check")[0], 2)
            self.write(f"`![alt]({dest})`")
            self.assertEqual(self.run_cli("check")[0], 0)
        for alt in ("$x$", "[@ref:one]"):
            self.write(f"![{alt}](a.png)")
            self.assertIn("替代文字", self.run_cli("check")[1])

    def test_resource_and_permission_errors(self):
        with self.assertRaises(MathError):
            latex_to_omml("x" * 16385)
        self.write("Plain.")
        with patch("agentdocxkit.pipeline.open", side_effect=PermissionError("denied")) as create:
            status, _, result = self.run_cli("build", "--format", "json")
        create.assert_called_once()
        self.assertEqual(status, 1)
        self.assertEqual(json.loads(result)["diagnostics"][0]["code"], "OUTPUT_PERMISSION")

    @unittest.skipUnless(sys.platform == "win32", "Windows PowerShell")
    def test_powershell_ignores_search_path(self):
        from agentdocxkit.word_layout import _powershell

        with patch.dict("os.environ", {"PATH": str(self.root)}):
            (self.root / "powershell.exe").touch()
            path = Path(_powershell())
            self.assertTrue(path.is_absolute())
            self.assertNotEqual(path.parent, self.root)

    def test_word_unavailable_keeps_structure_result(self):
        self.write("# Heading\n\nText.\n")
        self.build()
        with patch(
            "agentdocxkit.audit.inspect_layout", return_value={"status": "skipped", "reason": "Word unavailable"}
        ):
            status, result = self.audit(None, "--source", str(self.source), "--word")
            strict_status, strict_result = self.audit(None, "--source", str(self.source), "--require-word")
        self.assertEqual(status, 0)
        self.assertEqual(strict_status, 2)
        self.assertEqual(strict_result["diagnostics"][-1]["code"], "DOCX_WORD_REQUIRED")
        self.assertEqual(strict_result["evidence"]["structure_status"], "passed")
        self.assertEqual(result["evidence"]["structure_status"], "passed")
        self.assertEqual(result["evidence"]["word_layout"]["status"], "skipped")
        self.assertIn("source_comparison", result["evidence"])

    def test_refresh_publishes_only_on_success_and_keeps_input(self):
        self.write("# Heading\n\nText.\n")
        self.build()
        candidate = self.root / "refreshed.docx"
        original = self.output.read_bytes()
        with patch(
            "agentdocxkit.word_layout._run_word", return_value={"status": "skipped", "reason": "Word unavailable"}
        ):
            self.assertEqual(refresh_document(self.output, candidate)["status"], "skipped")
        self.assertFalse(candidate.exists())
        with patch("agentdocxkit.word_layout._run_word", return_value={"status": "passed"}):
            self.assertEqual(refresh_document(self.output, candidate)["status"], "passed")
        self.assertEqual(self.output.read_bytes(), original)
        self.assertEqual(candidate.read_bytes(), original)
        with patch("agentdocxkit.word_layout._run_word", return_value={"status": "error", "reason": "refresh failed"}):
            self.assertEqual(refresh_document(self.output, candidate, force=True)["status"], "error")
        self.assertEqual(candidate.read_bytes(), original)
        self.assertEqual(refresh_document(self.output, self.output, force=True)["status"], "error")

    def test_word_json_status_and_timeout(self):
        self.write("# Heading\n\nText.\n")
        _, _, checked = self.run_cli("check", "--format", "json")
        _, _, built = self.run_cli("build", "--format", "json")
        _, audited = self.audit(None, "--source", str(self.source))
        self.assertTrue(all(item["status"] == "ok" for item in (json.loads(checked), json.loads(built), audited)))
        skipped = {"status": "skipped", "reason": "Word unavailable"}
        candidate = self.root / "refreshed.docx"
        flags = ["refresh", str(self.output), "-o", str(candidate), "--format", "json", "--word-timeout", "12.5"]
        with patch("agentdocxkit.cli.refresh_document", return_value=skipped) as refresh:
            with redirect_stdout(StringIO()) as out:
                self.assertEqual(main(flags), 1)
            current = json.loads(out.getvalue())
            self.assertEqual((current["schema_version"], current["status"], current["output"]), (2, "error", None))
            self.assertEqual(current["word_refresh"]["status"], "skipped")
            refresh.assert_called_once_with(self.output, candidate, force=False, timeout=12.5)
        with patch("agentdocxkit.audit.inspect_layout", return_value=skipped) as inspect:
            status, result = self.audit(None, "--word", "--word-timeout", "12.5")
            self.assertEqual(
                (status, result["status"], result["evidence"]["word_layout"]["status"]), (0, "ok", "skipped")
            )
            inspect.assert_called_once()
            self.assertEqual(inspect.call_args.kwargs["timeout"], 12.5)

    def test_word_diagnostic_resolves_source_page_and_line(self):
        self.write("# Heading\n\nText.\n")
        self.build()
        issue = {"code": "WORD_PARAGRAPH_LINES", "source": "_ADKS0_3_p", "page": 4, "display_page": 2}
        with patch(
            "agentdocxkit.audit.inspect_layout",
            return_value={"headings": [{"style": "Heading 1", "number": "1"}], "status": "failed", "issues": [issue]},
        ):
            status, result = self.audit(None, "--source", str(self.source), "--word")
        self.assertEqual(status, 2)
        self.assertEqual(
            result["evidence"]["word_layout"]["issues"][0],
            {
                "code": "WORD_PARAGRAPH_LINES",
                "path": str(self.source),
                "line": 3,
                "page": 4,
                "display_page": 2,
            },
        )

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
        self.assertEqual(evidence["fields"], {"PAGE": 1, "REF": 8, "SEQ": 5})
        self.assertEqual(evidence["sequences"]["Listing"], 1)
        self.assertEqual(evidence["objects"], {"images": 1, "tables": 1, "equations": 3, "code_blocks": 1})

    def test_code_block_is_an_editable_single_cell_with_configurable_box(self):
        self.write("# 代码\n\n~~~python\nif ready:\n\tpass\n\n    # keep indentation\n~~~\n")
        profile = self.root / "code.toml"
        profile.write_text(
            'schema_version = 1\n[code]\nfill_color = "EEF1F5"\nborder_color = "A0ABB8"\nborder_width_pt = 0.75\n',
            encoding="utf-8",
        )
        xml = self.build("--profile", str(profile))
        (table,) = Document(self.output).tables
        self.assertEqual((len(table.rows), len(table.columns)), (1, 1))
        self.assertFalse(table.autofit)
        self.assertEqual(table.cell(0, 0).text, "if ready:\n\tpass\n\n    # keep indentation")
        self.assertEqual(xpath(xml, "//w:tcPr/w:shd/@w:fill"), ["EEF1F5"])
        self.assertEqual(xpath(xml, "//w:tblBorders/w:top/@w:color | //w:tblBorders/w:top/@w:sz"), ["6", "A0ABB8"])
        self.assertFalse(xpath(xml, "//w:cantSplit"))
        status, report = self.audit()
        self.assertEqual(status, 0)
        self.assertEqual(report["evidence"]["objects"]["code_blocks"], 1)
        self.assertEqual(report["evidence"]["objects"]["tables"], 0)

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
        self.assertEqual([issue["code"] for issue in report["diagnostics"]], ["DOCX_SOURCE_REF_MISSING"] * 2)
        self.assertIn("code:first", report["diagnostics"][0]["message"])

    def test_role_fonts_reach_styles_and_numbering_with_independent_fallbacks(self):
        self.write((EXAMPLE / "report.md").read_text(encoding="utf-8"))
        shutil.copyfile(EXAMPLE / "flow.png", self.root / "flow.png")
        profile = self.root / "fonts.toml"
        profile.write_text(
            'schema_version=1\n[typography]\nfont="Times New Roman"\neast_asia_font="宋体"\n'
            '[body]\nfont="Aptos"\n[headings]\neast_asia_font="黑体"\n'
            '[figure_caption]\neast_asia_font="楷体"\n[table_caption]\nposition="below"\n',
            encoding="utf-8",
        )
        self.build("--profile", str(profile))
        flags = ("--source", str(self.source), "--profile", str(profile))
        status, report = self.audit(None, *flags)
        self.assertEqual(status, 0)
        styles = report["evidence"]["styles"]
        expected = {
            "Normal": ("Aptos", "宋体"),
            "Heading 1": ("Times New Roman", "黑体"),
            "ADK Figure Caption": ("Times New Roman", "楷体"),
            "ADK Table Text": ("Times New Roman", "宋体"),
        }
        self.assertEqual({role: (styles[role]["font"], styles[role]["east_asia_font"]) for role in expected}, expected)
        numbering = part(self.output, "numbering")
        self.assertEqual(xpath(numbering, "//w:lvl[w:pStyle/@w:val='Heading1']/w:rPr/w:rFonts/@w:eastAsia"), ["黑体"])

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
        self.assertEqual(status, 0)
        self.assertIsNone(report["evidence"]["profile"]["build_fingerprint"])
        with patch("agentdocxkit.audit.inspect_layout", return_value={"status": "skipped", "reason": "test"}):
            status, report = self.audit(None, *flags, "--require-word")
        self.assertEqual(status, 2)
        self.assertIn("DOCX_PROFILE_MISSING", [item["code"] for item in report["diagnostics"]])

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

    @unittest.skipUnless(sys.platform == "win32" and shutil.which("powershell.exe"), "Windows PowerShell")
    def test_low_integrity_skips_word_before_com_activation(self):
        groups = subprocess.check_output(["whoami.exe", "/groups", "/fo", "csv", "/nh"])
        if b'"S-1-16-4096"' not in groups:
            self.skipTest("requires a low-integrity Windows test process")
        self.write("正文")
        self.build()
        candidate = self.root / "review.docx"
        result = refresh_document(self.output, candidate, timeout=10)
        self.assertEqual(result["status"], "skipped")
        self.assertIn("Low integrity", result["reason"])
        self.assertFalse(candidate.exists())
        status, audit = self.audit(None, "--source", str(self.source), "--require-word", "--word-timeout", "10")
        self.assertEqual(status, 2)
        self.assertEqual(audit["evidence"]["structure_status"], "passed")
        self.assertEqual(audit["evidence"]["word_layout"]["status"], "skipped")

    def test_refresh_denied_staging_directory_fails_once(self):
        with (
            patch.object(Path, "mkdir", side_effect=PermissionError("denied")) as mkdir,
            patch("agentdocxkit.word_layout._run_word") as word,
        ):
            result = refresh_document(self.output, self.root / "review.docx")
        self.assertEqual(result, {"status": "error", "reason": "denied"})
        mkdir.assert_called_once()
        word.assert_not_called()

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

    def test_refresh_preserves_timeout_when_cleanup_fails(self):
        self.output.write_bytes(b"draft")
        candidate = self.root / "review.docx"
        candidate.write_bytes(b"old")
        with (
            patch("agentdocxkit.word_layout._run_word", return_value={"status": "error", "reason": "timeout"}),
            patch("agentdocxkit.word_layout.shutil.rmtree", side_effect=PermissionError("locked")),
        ):
            result = refresh_document(self.output, candidate, force=True)
        self.assertIn("timeout", result["reason"])
        self.assertIn(".adk-refresh-", result["reason"])
        self.assertEqual(candidate.read_bytes(), b"old")

    def test_word_timeout_does_not_dump_script(self):
        import subprocess

        from agentdocxkit.word_layout import _run_word

        timeout = subprocess.TimeoutExpired(["powershell", "private-script"], 20)
        with (
            patch("agentdocxkit.word_layout.os", name="os") as system,
            patch("agentdocxkit.word_layout._powershell", return_value="ps"),
            patch("agentdocxkit.word_layout.subprocess.run", side_effect=timeout),
        ):
            system.name = "nt"
            result = _run_word(self.output, {"operation": "audit"}, timeout=20)
        self.assertEqual(result["status"], "error")
        self.assertIn("20", result["reason"])
        self.assertNotIn("private-script", result["reason"])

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

    def test_same_manuscript_moves_captions_and_changes_reference_labels(self):
        self.write((EXAMPLE / "report.md").read_text(encoding="utf-8"))
        shutil.copyfile(EXAMPLE / "flow.png", self.root / "flow.png")
        technical = self.build("--profile", str(SINGLE_PROFILE))
        memo = self.build("--profile", str(ENGLISH_PROFILE), "--force")
        self.assertEqual(
            sorted(xpath(technical, "//w:bookmarkStart/@w:name")), sorted(xpath(memo, "//w:bookmarkStart/@w:name"))
        )
        self.assertEqual(xpath(memo, "//w:pgSz/@w:w | //w:pgSz/@w:h"), ["12240", "15840"])
        self.assertIn("Exhibit 1", xpath(memo, "//w:t/text()"))
        self.assertIn("Data table 1", xpath(memo, "//w:t/text()"))
        self.assertIn("Source 1.", xpath(memo, "//w:t/text()"))
        self.assertIn("Equation 1", xpath(memo, "//w:t/text()"))
        self.assertTrue(
            xpath(
                memo,
                "//w:p[w:pPr/w:pStyle/@w:val='ADKReferences']"
                "[w:r/w:t='Source ' and w:r/w:t='.']/w:r/w:instrText"
                "[contains(., 'SEQ Reference')]",
            )
        )
        self.assertIn("Page ", xpath(part(self.output, "footer1"), "//w:t/text()"))
        for document, next_object in ((technical, "w:tbl"), (memo, "w:p[w:r/w:drawing]")):
            style = "ADKTableCaption" if document is technical else "ADKFigureCaption"
            self.assertTrue(
                xpath(document, f"//w:p[w:pPr/w:pStyle/@w:val='{style}']/following-sibling::*[1]/self::{next_object}")
            )
        self.assertTrue(
            xpath(memo, "//w:tbl/following-sibling::*[1]/self::w:p[w:pPr/w:pStyle/@w:val='ADKTableCaption']")
        )
        self.assertTrue(xpath(memo, "//w:tblBorders/w:insideH[@w:val='single' and @w:color='556B85']"))
        self.assertTrue(
            xpath(
                memo,
                "//w:p[w:pPr/w:pStyle/@w:val='ADKEquation']/m:oMath"
                "/preceding-sibling::w:r/w:instrText[contains(., 'SEQ Equation')]",
            )
        )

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

    def test_strict_audit_rejects_unknown_profile_prefix(self):
        self.write("旧文档")
        self.build()
        doc = Document(self.output)
        digest = doc.core_properties.identifier.rsplit(":", 1)[1]
        doc.core_properties.identifier = "urn:agentdockit:profile:sha256:" + digest
        doc.save(self.output)
        status, result = self.audit(None, "--source", str(self.source))
        self.assertEqual(status, 0)
        self.assertIsNone(result["evidence"]["profile"]["build_fingerprint"])
        with patch("agentdocxkit.audit.inspect_layout", return_value={"status": "skipped", "reason": "test"}):
            status, result = self.audit(None, "--source", str(self.source), "--require-word")
        self.assertEqual(status, 2)
        self.assertIn("DOCX_PROFILE_MISSING", [issue["code"] for issue in result["diagnostics"]])

    def test_proofing_defaults_and_theme_follow_profile(self):
        self.write("中文 English 日本語")
        for language, east_asia in (("en-US", "zh-CN"), ("en-GB", "ja-JP")):
            flags = []
            if language == "en-GB":
                profile = self.root / "languages.toml"
                profile.write_text(
                    'schema_version=1\n[typography]\nlanguage="en-GB"\neast_asia_language="ja-JP"\n'
                    'font="Times New Roman"\neast_asia_font="宋体"\n',
                    encoding="utf8",
                )
                flags = ["--profile", str(profile)]
            self.build("--force", *flags)
            styles = part(self.output, "styles")
            settings = part(self.output, "settings")
            for xml, selector in (
                (styles, "./w:docDefaults/w:rPrDefault/w:rPr/w:lang"),
                (settings, "./w:themeFontLang"),
            ):
                self.assertEqual(xpath(xml, selector + "/@w:val"), [language])
                self.assertEqual(xpath(xml, selector + "/@w:eastAsia"), [east_asia])
            self.assertFalse(xpath(styles, "//w:style//w:lang"))
            with ZipFile(self.output) as archive:
                self.assertNotIn("word/stylesWithEffects.xml", archive.namelist())
            if flags:
                normal = "//w:style[@w:styleId='Normal']/w:rPr/w:rFonts"
                self.assertEqual(xpath(styles, normal + "/@w:ascii"), ["Times New Roman"])
                self.assertEqual(xpath(styles, normal + "/@w:eastAsia"), ["宋体"])
                status, report = self.audit(None, "--source", str(self.source))
                self.assertEqual(status, 2)
                self.assertIn("DOCX_PROFILE_MISMATCH", [d["code"] for d in report["diagnostics"]])
        for bad in ("zh_CN", "en--US", "zh CN", "123"):
            profile.write_text(f'schema_version=1\n[typography]\neast_asia_language="{bad}"', encoding="utf8")
            with self.assertRaises(InputError):
                load_profile(profile)

    def test_compatibility_mode_keeps_other_settings(self):
        self.write("正文")
        self.build()
        original = Document().settings.element
        settings = part(self.output, "settings")
        select = "./w:compat/w:compatSetting"
        self.assertEqual(xpath(settings, select + "[@w:name='compatibilityMode']/@w:val"), ["15"])
        other = select + "[@w:name!='compatibilityMode']"
        self.assertEqual([n.attrib for n in xpath(settings, other)], [n.attrib for n in original.xpath(other)])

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

    def test_default_contents_follow_eligible_body_headings_and_respect_overrides(self):
        profile = self.root / "contents.toml"
        for source, enabled, expected in (
            ("# 单篇", None, False),
            ("# 正文\n\n# 附录\n\n{: toc=false }", None, False),
            ("# 第一章\n\n# 第二章", None, True),
            ("# 第一章\n\n# 第二章", "false", False),
            ("# 单篇", "true", True),
        ):
            with self.subTest(source=source, enabled=enabled):
                self.write(source)
                args = ["--force"]
                if enabled:
                    profile.write_text(f"schema_version=1\n[contents]\nenabled={enabled}\n", encoding="utf8")
                    args.extend(["--profile", str(profile)])
                xml = self.build(*args)
                instructions = xpath(xml, "//w:instrText[contains(.,'TOC')]/text()")
                self.assertEqual(len(instructions), int(expected))
                if expected:
                    self.assertIn(r'\o "1-2"', instructions[0])

    def test_omitted_profile_uses_configured_chinese_styles_and_six_heading_levels(self):
        headings = "\n\n".join(f"{'#' * level} 第 {level} 级标题" for level in range(1, 7))
        self.write(
            "# 摘要\n\n{: number=false }\n\n"
            + headings
            + "\n\n一段正文。\n\n| 字段 | 结果 |\n| --- | --- |\n| 样本 | 通过 |\n\n"
            "::: references\n- {#ref:one} 示例资料。\n:::"
        )
        xml = self.build()
        self.assertTrue(xpath(xml, "//w:pStyle[@w:val='Heading6']"))
        self.assertEqual(xpath(xml, "//w:p[w:r/w:t='摘要']/w:pPr/w:numPr/w:numId/@w:val"), ["0"])
        self.assertEqual(
            xpath(xml, "//w:pPr[w:pStyle[starts-with(@w:val, 'Heading')]]/w:numPr/w:ilvl/@w:val"),
            ["0", "1", "2", "3", "4", "5"],
        )
        numbering = part(self.output, "numbering")
        self.assertEqual(
            xpath(numbering, "//w:abstractNum[w:lvl/w:pStyle/@w:val='Heading1']/w:lvl/w:lvlText/@w:val"),
            ["%1、", "%2", "%2.%3", "%2.%3.%4", "%2.%3.%4.%5", "%2.%3.%4.%5.%6"],
        )
        self.assertEqual(xpath(xml, "//w:p[w:pPr/w:pStyle/@w:val='ADKReferencesHeading']/w:r/w:t/text()"), ["参考文献"])
        self.assertTrue(xpath(xml, "//w:p[w:pPr/w:pStyle/@w:val='ADKReferencesHeading']/w:pPr/w:pageBreakBefore"))
        self.assertEqual(xpath(xml, "//w:pgNumType/@w:start"), ["1"])
        self.assertEqual(xpath(part(self.output, "footer1"), "//w:instrText/text()"), [r" PAGE \* ARABIC "])
        margins = xpath(xml, "//w:pgMar")[0]
        for edge, value in {"top": "1440", "bottom": "1440", "left": "1803", "right": "1803"}.items():
            self.assertEqual(xpath(margins, f"@w:{edge}"), [value])
        self.assertEqual(xpath(xml, "//w:tcPr/w:vAlign/@w:val"), ["center"] * 4)

        styles = part(self.output, "styles")
        normal = xpath(styles, "//w:style[@w:styleId='Normal']")[0]
        self.assertEqual(xpath(normal, "./w:rPr/w:sz/@w:val"), ["24"])
        self.assertEqual(xpath(normal, "./w:pPr/w:jc/@w:val"), ["both"])
        self.assertEqual(xpath(normal, "./w:pPr/w:ind/@w:firstLineChars"), ["200"])
        self.assertEqual(xpath(normal, "./w:pPr/w:spacing/@w:line"), ["360"])
        for attribute in ("before", "after", "beforeLines", "afterLines"):
            self.assertEqual(xpath(normal, f"./w:pPr/w:spacing/@w:{attribute}"), ["0"])
        for level in range(1, 7):
            heading = xpath(styles, f"//w:style[@w:styleId='Heading{level}']")[0]
            self.assertEqual(
                xpath(heading, "./w:rPr/w:sz/@w:val"), ["32" if level == 1 else "28" if level == 2 else "24"]
            )
            self.assertEqual(xpath(heading, "./w:pPr/w:jc/@w:val"), ["center" if level == 1 else "left"])
            self.assertEqual(bool(xpath(heading, "./w:pPr/w:pageBreakBefore")), level == 1)
            self.assertTrue(xpath(heading, "./w:rPr/w:b[not(@w:val='0')]"))
            self.assertEqual(xpath(heading, "./w:rPr/w:rFonts/@w:eastAsia"), ["宋体"])
        for style_id in ("Normal", "ADKFigureCaption", "ADKTableCaption", "ADKTableText"):
            style = xpath(styles, f"//w:style[@w:styleId='{style_id}']")[0]
            self.assertEqual(xpath(style, "./w:rPr/w:rFonts/@w:eastAsia"), ["宋体"])
            if style_id != "Normal":
                self.assertEqual(xpath(style, "./w:rPr/w:sz/@w:val"), ["21"])
                self.assertEqual(xpath(style, "./w:pPr/w:jc/@w:val"), ["center"])
        self.assertEqual(xpath(styles, "//w:style[@w:styleId='ADKFigureCaption']//w:spacing/@w:afterLines"), ["50"])
        self.assertEqual(xpath(styles, "//w:style[@w:styleId='ADKTableCaption']//w:spacing/@w:beforeLines"), ["50"])

    def test_nested_lists_links_and_code_are_native(self):
        self.write("""# Markdown

3. **Bold** and *italic* with [a link](https://example.org).
   - `$x$`
   - > 引用
4. Next item.

```text
[@fig:ignored] $untouched
```

{{page-break}}
""")
        xml = self.build()
        self.assertEqual(len(xpath(xml, "//w:hyperlink/@r:id")), 1)
        self.assertTrue(xpath(xml, "//w:r[w:t='Bold']/w:rPr/w:b"))
        self.assertTrue(xpath(xml, "//w:r[w:t='italic']/w:rPr/w:i"))
        self.assertEqual(
            xpath(xml, "//w:p[w:pPr/w:pStyle/@w:val='ADKList']/w:pPr/w:numPr/w:ilvl/@w:val"), ["0", "1", "1", "0"]
        )
        self.assertIn("3", xpath(part(self.output, "numbering"), "//w:startOverride/@w:val"))
        self.assertEqual(xpath(xml, "//w:br/@w:type"), ["page"])
        self.assertIn("[@fig:ignored] $untouched", xpath(xml, "//w:t/text()"))
        self.assertFalse(xpath(xml, "//m:oMath"))

    def test_check_and_build_share_ordered_source_diagnostics(self):
        self.write("""# 报告

第一行
另见 [@fig:missing]。

![缺图](unknown.png)

![另一个图](bad.png)

$$
\u005cunknown{x}
$$

| 项 |
| --- |

{: widths_cm=[1, 2] }
""")
        (self.root / "bad.png").write_bytes(b"not an image")
        checked = self.run_cli("check")
        built = self.run_cli("build")
        self.assertEqual(checked[:2], built[:2])
        self.assertEqual(checked[0], 2)
        self.assertEqual(
            [line.split(".md:", 1)[1].split(":", 1)[0] for line in checked[1].splitlines()], ["4", "6", "8", "10", "17"]
        )
        self.assertFalse(self.output.exists())

    def test_unclosed_and_invalid_extensions(self):
        cases = [
            ("# H\n\nUnchecked $x", "行内公式"),
            ("# H\n\n$$\nx", "缺少结束的 $$"),
            ("# H\n\n正文\n\n{: id='fig:bad' }", "属性行"),
            ("# H\n\n{: number='false' }", "块属性 number 的值无效"),
            ("> ::: references\n> - {#ref:item} Example\n> :::", "参考文献块须位于正文顶层"),
            ("# H\n\n::: references\n- bad\n:::", "每条参考文献"),
            ("# H\n\n<b>bad</b>", "HTML"),
            ("# H\n\n$$\nx\n$$\n\n{: id='eq:test', number=false }", "须可编号"),
            ("# H\n\n### skipped", "逐级展开"),
        ]
        for source, message in cases:
            with self.subTest(source=source):
                self.write(source)
                status, errors, _ = self.run_cli("check", "--profile", str(SINGLE_PROFILE))
                self.assertEqual(status, 2)
                self.assertIn(message, errors)

    def test_chapter_link_diagnostic_and_resolution(self):
        first = self.source
        second = self.root / "第二 章.md"
        second.write_text("# 目标 标题\n\n# 目标 标题", encoding="utf8")
        self.source = self.root / "report.toml"
        self.write('schema_version=1\nsources=["技术报告.md","第二 章.md"]')
        first.write_text("[错章](#目标-标题)", encoding="utf8")
        status, _, raw = self.run_cli("check", "--format", "json")
        self.assertEqual(status, 2)
        (issue,) = json.loads(raw)["diagnostics"]
        self.assertEqual((issue["code"], issue["line"]), ("HEADING_NOT_FOUND", 1))
        self.assertIn("#目标-标题", issue["message"])
        self.assertIn("(<第二 章.md#目标-标题>)", issue["hint"])
        first.write_text(
            "# 目标 标题\n\n[本章](#目标-标题) [跨章](<第二 章.md#目标-标题>) "
            "[重名](<第二 章.md#目标-标题-1>) [外部](https://example.org/#目标-标题)",
            encoding="utf8",
        )
        xml = self.build()
        self.assertEqual(len(set(xpath(xml, "//w:hyperlink/@w:anchor"))), 3)
        self.assertEqual(len(xpath(xml, "//w:hyperlink/@r:id")), 1)
        self.assertEqual(self.audit(None, "--source", str(self.source))[0], 0)

    def test_display_formula_reports_each_bad_span_once(self):
        for text, count in (("$$x=1$$", 1), ("前 $$x$$ 后 $$y$$", 2), ("$$x$$ 和 [@bad]", 2)):
            with self.subTest(text=text):
                _, issues = parse_manuscript(self.source, "正文\n\n" + text)
                self.assertEqual([i.location.line for i in issues], [3] * count)
                self.assertEqual(len({i.message for i in issues}), count)
        self.write("$x$ 和 $y$，`$$literal$$`\n\n$$\nx=1\n$$\n\n~~~\n$$x$$\n~~~")
        self.assertEqual(self.run_cli("check")[0], 0)

    def test_custom_caption_labels_preserve_fields_and_bookmarks(self):
        self.write(
            "见 [@fig:sample] 和 [@tab:sample]。\n\n![]()\n\n"
            "{: id='fig:sample', caption='样图' }\n\n|a|b|\n|---|---|\n|1|2|\n\n"
            "{: id='tab:sample', caption='样表' }"
        )
        profile = self.root / "labels.toml"
        profile.write_text(
            'schema_version=1\n[figure_caption]\nnumber_pattern="Figure {n}"\n'
            '[table_caption]\nnumber_pattern="Table {n}"\n[figures]\nplaceholder="[Image placeholder]"',
            encoding="utf8",
        )
        custom = self.build("--profile", str(profile))
        self.assertEqual(self.audit(None, "--source", str(self.source), "--profile", str(profile))[0], 0)
        status, result = self.audit(None, "--source", str(self.source))
        self.assertEqual(status, 2)
        self.assertIn("DOCX_PROFILE_MISMATCH", [d["code"] for d in result["diagnostics"]])
        default = self.build("--force")
        for xml, expected in (
            (custom, ("Figure 1", "Table 1", "[Image placeholder]")),
            (default, ("图 1", "表 1", "〔此处插入图片〕")),
        ):
            text = "".join(xpath(xml, "//w:t/text()"))
            for label in expected:
                self.assertIn(label, text)
        for selector in ("//w:instrText/text()", "//w:bookmarkStart/@w:name"):
            self.assertEqual(xpath(custom, selector), xpath(default, selector))
        self.assertEqual(self.audit(None, "--source", str(self.source))[0], 0)

    def test_english_contents_and_placeholder(self):
        self.write("![sample]()")
        profile = self.root / "english.toml"
        profile.write_text(
            ENGLISH_PROFILE.read_text(encoding="utf8").replace("[contents]", "[contents]\nenabled=true"),
            encoding="utf8",
        )
        xml = self.build("--profile", str(profile))
        text = "".join(xpath(xml, "//w:t/text()"))
        self.assertIn("Contents…", text)
        self.assertIn("[Image placeholder]", text)
        self.assertNotIn("目录", text)
        self.assertEqual(self.audit(None, "--source", str(self.source), "--profile", str(profile))[0], 0)

    def test_stable_key_renumbers_after_moving_target(self):
        first = "![流水线一]()\n\n{: id='fig:first', caption='流水线一' }\n"
        second = "![流水线二]()\n\n{: id='fig:second', caption='流水线二' }\n"
        prefix = "# 报告\n\n见 [@fig:second]。\n\n"
        self.write(prefix + first + "\n" + second)
        original = self.build()
        self.write(prefix + second + "\n" + first)
        moved = self.build("--force")
        select = '//w:p[w:r/w:t="见 "]/w:r/w:t/text()'
        self.assertIn("图 2", xpath(original, select))
        self.assertIn("图 1", xpath(moved, select))
        self.assertEqual(
            xpath(original, '//w:instrText[starts-with(., " REF ")]/text()'),
            xpath(moved, '//w:instrText[starts-with(., " REF ")]/text()'),
        )
        self.write(prefix + second + "\n" + second)
        status, errors, _ = self.run_cli("check")
        self.assertEqual(status, 2)
        self.assertIn("重复的标识 fig:second", errors)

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

    def test_decimal_and_unnumbered_heading_profiles(self):
        profile = self.root / "heading.toml"
        self.write("# Report\n\n## Analysis")
        for setting in ("decimal", "none"):
            with self.subTest(setting=setting):
                profile.write_text(f'schema_version=1\n[headings]\nnumbering="{setting}"\n', encoding="utf-8")
                body = self.build("--profile", str(profile), "--force")
                levels = xpath(body, "//w:pPr/w:numPr/w:ilvl/@w:val")
                self.assertEqual(levels, ["0", "1"] if setting == "decimal" else [])
                if setting == "decimal":
                    numbering = part(self.output, "numbering")
                    self.assertEqual(
                        xpath(numbering, "//w:lvl[w:pStyle/@w:val='Heading2']/w:lvlText/@w:val"), ["%1.%2"]
                    )

    def test_atomic_replacement_and_cleanup_after_render_failure(self):
        self.write("# Original")
        self.build()
        original = self.output.read_bytes()
        self.write("# Replacement")
        self.assertEqual(self.run_cli("build")[0], 1)
        self.assertEqual(self.output.read_bytes(), original)

        def partial(_ready, stream):
            stream.write(b"partial docx")
            raise OSError("disk full")

        with patch("agentdocxkit.pipeline.render", partial):
            self.assertEqual(self.run_cli("build", "--force")[0], 1)
        self.assertEqual(self.output.read_bytes(), original)
        self.assertFalse(list(self.root.glob("*.tmp")))
        self.build("--force")
        self.assertEqual(Document(self.output).paragraphs[0].text, "Replacement")

    def test_relative_resources_with_unicode_from_another_directory(self):
        images = self.root / "图片"
        images.mkdir()
        shutil.copyfile(EXAMPLE / "flow.png", images / "系统 图.png")
        self.write("# 报告\n\n![我的图](<图片/系统 图.png>)")
        another = self.root / "other"
        another.mkdir()
        command = [sys.executable, "-m", "agentdocxkit", "build", str(self.source), "-o", str(self.output)]
        result = subprocess.run(command, cwd=another, capture_output=True, timeout=20)
        self.assertEqual(result.returncode, 0, result.stderr.decode(errors="replace"))
        self.assertEqual(len(Document(self.output).inline_shapes), 1)

    def test_corrupt_image_payload_with_valid_dimensions(self):
        png = bytearray((EXAMPLE / "flow.png").read_bytes())
        start = png.index(b"IDAT") + 4
        png[start : start + 2] = b"\x00\x00"
        (self.root / "broken.png").write_bytes(png)
        self.write("# 报告\n\n![损坏](broken.png)")
        status, errors, _ = self.run_cli("check")
        self.assertEqual(status, 2)
        self.assertIn("图片损坏或格式不受支持", errors)

    def test_library_and_cli_report_invalid_toml_fields(self):
        profile = self.root / "settings.toml"
        profile.write_text("schema_version=1\n[page]\nmagic_cm=2\n", encoding="utf-8")
        with self.assertRaisesRegex(InputError, r"settings\.toml:3:.*page\.magic_cm"):
            load_profile(str(profile))
        self.write("# Report")
        self.assertEqual(self.run_cli("check", "--profile", str(profile))[0], 2)

    def test_invalid_styles_and_number_patterns_are_rejected_during_check(self):
        profile = self.root / "invalid.toml"
        self.write("# Report")
        cases = (
            ('[figure_caption]\nnumber_pattern="Figure {n} {n}"', "figure_caption.number_pattern"),
            ('[tables]\nstyle="Missing style"', "Word 表格样式名称"),
            ('[equations]\nalignment="left"\nnumber_side="left"', "公式和编号"),
            ('[headings]\nnumbering="custom"\nlevels=[{size_pt=11, format="decimal", pattern="%2"}]', "须包含 %1"),
        )
        for config, message in cases:
            with self.subTest(config=config):
                profile.write_text("schema_version=1\n" + config + "\n", encoding="utf-8")
                status, error, _ = self.run_cli("check", "--profile", str(profile))
                self.assertEqual(status, 2)
                self.assertIn(message, error)

    def test_caption_references_and_formulas_use_the_inline_pipeline(self):
        shutil.copyfile(EXAMPLE / "flow.png", self.root / "flow.png")
        self.write("""# 标题

![地图替代文字](flow.png)

{: id="fig:map", caption="**地图** $x^2$ 见 [@ref:paper]" }

| 字段 |
| --- |
| 数值 |

{: caption="表格数据见 [@ref:paper]" }

::: references
- {#ref:paper} 文献
:::
""")
        xml = self.build()
        captions = xpath(
            xml, "//w:p[w:pPr/w:pStyle/@w:val='ADKFigureCaption' or w:pPr/w:pStyle/@w:val='ADKTableCaption']"
        )
        self.assertEqual(len(captions), 2)
        for caption in captions:
            self.assertTrue(xpath(caption, ".//w:instrText[starts-with(., ' REF ')]"))
            self.assertNotIn("[@", "".join(xpath(caption, ".//w:t/text()")))
        self.assertTrue(xpath(captions[0], ".//m:oMath"))
        self.assertTrue(xpath(captions[0], ".//w:r[w:t='地图']/w:rPr/w:b"))
        self.assertEqual(xpath(xml, "//*[local-name()='docPr']/@descr"), ["地图替代文字"])

        self.write("# 标题\n\n| 列 |\n| --- |\n\n{: caption='见 [@ref:missing]' }\n")
        status, stderr, stdout = self.run_cli("check", "--format", "json")
        self.assertEqual((status, stderr), (2, ""))
        (issue,) = json.loads(stdout)["diagnostics"]
        self.assertEqual((issue["code"], issue["line"]), ("REFERENCE_NOT_FOUND", 6))

    def test_table_width_validation_uses_gfm_pipes(self):
        self.write(r"""# 标题

| 字段 | 结果 |
| --- | --- |
| a\|b | `x\|y` |
| 只有一项 |
| 第一项 | 第二项 | 多余 |
""")
        checked = self.run_cli("check", "--format", "json")
        built = self.run_cli("build", "--format", "json")
        self.assertEqual(checked, built)
        status, stderr, stdout = checked
        self.assertEqual((status, stderr), (2, ""))
        (issue,) = json.loads(stdout)["diagnostics"]
        self.assertEqual((issue["code"], issue["line"]), ("TABLE_EXTRA_CELLS", 7))
        self.assertFalse(self.output.exists())
        self.write(self.source.read_text(encoding="utf-8-sig").split("| 第一项")[0])
        self.assertIn("x|y", xpath(self.build(), "//w:t/text()"))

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


class MarkdownAndMathTests(unittest.TestCase):
    def test_layout_reference_matches_declared_fields(self):
        reference = (ROOT / "skills" / "agentdocxkit" / "references" / "layouts.md").read_text(encoding="utf-8")
        table = reference.split("<!-- profile-fields:start -->\n", 1)[1].split("<!-- profile-fields:end -->", 1)[0]
        rows = []
        for section, names in configuration_fields().items():
            rows.append(f"| `{section}` | " + "、".join(f"`{name}`" for name in names) + " |")
        self.assertEqual(table.splitlines()[2:], rows)

    def test_literal_dollars_and_custom_tokens_inside_code(self):
        text = r"Price \$12, `$x$ [@ref:raw]` and $\frac{1}{x}$."
        source, errors = parse_manuscript(Path("file.md"), text)
        self.assertEqual(errors, [])
        spans = source.blocks[0].content
        self.assertEqual([span.kind for span in spans], ["text", "code", "text", "math", "text"])
        self.assertEqual(spans[0].text, "Price $12, ")
        self.assertEqual(spans[3].text, r"\frac{1}{x}")

    def test_supported_native_equation_structures(self):
        math = latex_to_omml(r"\mathbf{\alpha}_i = \left.\sqrt[3]{x}\right| + \frac{1}{m}\sum_{i=1}^N x_i")
        parsed = etree.fromstring(etree.tostring(math))
        for tag in ("rad", "f", "sSub", "nary", "d"):
            self.assertTrue(xpath(parsed, f"//m:{tag}"))
        self.assertEqual(xpath(parsed, "//m:rad/m:deg//m:t/text()"), ["3"])
        self.assertEqual(xpath(parsed, "//m:begChr/@m:val"), [""])
        self.assertIn("α", xpath(parsed, "//m:t/text()"))

    def test_invalid_latex_is_rejected(self):
        for value in ("", r"\begin{matrix}", "x_{", r"\sqrt[]{x}", "x^1^2"):
            with self.subTest(value=value), self.assertRaises(MathError):
                latex_to_omml(value)

    def test_escaped_latex_punctuation_in_text_mode(self):
        math = latex_to_omml(r"\text{\{price: \$5\}}")
        self.assertEqual(xpath(math, "//m:t/text()"), ["{price: $5}"])


if __name__ == "__main__":
    unittest.main()
