import json
import shutil
import subprocess
import sys
from pathlib import Path
from unittest.mock import patch

from docx import Document
from report_support import EXAMPLE, SINGLE_PROFILE, ReportCase, xpath

from agentdocxkit.diagnostics import InputError
from agentdocxkit.ooxml.images import _read_image
from agentdocxkit.ooxml.math import MathError, latex_to_omml
from agentdocxkit.source.parser import parse_chapter
from agentdocxkit.source.profiles import load_profile


class ValidationTests(ReportCase):
    def test_chapter_link_positions_reset(self):
        for text, expected in (
            ("# Title\n\nIntro\n[x](file:/a)", [4]),
            ("[ok](https://example.org)", []),
            ("[ref]: file:/bad", [1]),
            ("# Next\n\n[x](file:/b)", [3]),
        ):
            _, issues = parse_chapter(self.source, text)
            self.assertEqual([i.location.line for i in issues], expected)

    def test_formula_cache_is_per_prepare_and_reports_each_occurrence(self):
        self.source = self.root / "report.toml"
        self.write('schema_version=1\nsources=["a.md","b.md"]')
        (self.root / "a.md").write_text("Inline $x$.\n", encoding="utf8")
        (self.root / "b.md").write_text("Body\n\n$$\nx\n$$\n", encoding="utf8")
        with patch("agentdocxkit.preparation.resources.latex_to_omml", wraps=latex_to_omml) as convert:
            xml = self.build()
            convert.assert_called_once_with("x")
            self.assertEqual(len(xpath(xml, "//m:oMath")), 2)
        with patch("agentdocxkit.preparation.resources.latex_to_omml", side_effect=MathError("bad")) as convert:
            status, _, output = self.run_cli("check", "--format", "json")
            convert.assert_called_once_with("x")
        self.assertEqual(status, 2)
        issues = json.loads(output)["diagnostics"]
        self.assertEqual(
            [(Path(i["path"]).name, i["line"], i["code"]) for i in issues],
            [("a.md", 1, "MATH_INVALID"), ("b.md", 3, "MATH_INVALID")],
        )

    def test_caption_position_and_list_role_are_observed_in_output(self):
        self.write('|A|B|\n|---|---|\n|1|2|\n\n{: caption="Caption"}\n\n1. Item\n')
        self.build()
        self.assertEqual(self.audit(None, "--source", str(self.source))[0], 0)
        for change in ("position", "role"):
            with self.subTest(change=change):
                doc = Document(self.output)
                caption = next(p for p in doc.paragraphs if "Caption" in p.text)
                self.assertEqual(caption.style.name, "ADK Table Caption")
                if change == "position":
                    doc.tables[0]._tbl.addnext(caption._p)
                else:
                    next(p for p in doc.paragraphs if "Item" in p.text).style = "Normal"
                altered = self.root / f"{change}.docx"
                doc.save(altered)
                status, result = self.audit(altered, "--source", str(self.source))
                self.assertNotEqual(status, 0)
                self.assertIn("DOCX_SOURCE_CHAPTER_CONTENT", [d["code"] for d in result["diagnostics"]])

    def test_invalid_containers_depth_and_word_limits_fail_before_build(self):
        for source, reason in [
            (">", "Empty block quote"),
            ("-", "Empty list item"),
            ("#", "Empty heading"),
            ("> " * 22 + "GONE\n\nEND", "nesting too deep"),
            ("- " + "> " * 21 + "x", "nesting too deep"),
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
        with patch("agentdocxkit.ooxml.images._read_image", wraps=_read_image) as decode:
            self.assertEqual(self.run_cli("check")[0], 0)
            decode.assert_called_once_with(image)
        image.write_bytes(image.read_bytes()[:80])
        with patch("agentdocxkit.ooxml.images._read_image", wraps=_read_image) as decode:
            status, _, output = self.run_cli("check", "--format", "json")
            decode.assert_called_once_with(image)
        self.assertEqual(status, 2)
        issues = json.loads(output)["diagnostics"]
        self.assertEqual({i["code"] for i in issues}, {"IMAGE_INVALID"})
        self.assertEqual({Path(i["path"]).name for i in issues}, {"report.toml", "a.md", "b.md"})

    def test_image_destinations_and_alt_extensions_fail_explicitly(self):
        for dest in ("file:/a.png", "javascript:foo", "vbscript:foo"):
            self.write(f"![alt]({dest})")
            self.assertEqual(self.run_cli("check")[0], 2)
            self.write(f"`![alt]({dest})`")
            self.assertEqual(self.run_cli("check")[0], 0)
        for alt in ("$x$", "[@ref:one]"):
            self.write(f"![{alt}](a.png)")
            self.assertIn("alt text", self.run_cli("check")[1])

    def test_resource_and_permission_errors(self):
        with self.assertRaises(MathError):
            latex_to_omml("x" * 16385)
        self.write("Plain.")
        with patch("agentdocxkit.output.open", side_effect=PermissionError("denied")) as create:
            status, _, result = self.run_cli("build", "--format", "json")
        create.assert_called_once()
        self.assertEqual(status, 1)
        self.assertEqual(json.loads(result)["diagnostics"][0]["code"], "OUTPUT_PERMISSION")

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
            ("# H\n\nUnchecked $x", "inline $"),
            ("# H\n\n$$\nx", "Missing closing $$"),
            ("# H\n\n正文\n\n{: id='fig:bad' }", "Attributes must follow"),
            ("# H\n\n{: number='false' }", "Invalid value for block attribute number"),
            ("> ::: references\n> - {#ref:item} Example\n> :::", "Move the bibliography"),
            ("# H\n\n::: references\n- bad\n:::", "Reference text"),
            ("# H\n\n<b>bad</b>", "HTML"),
            ("# H\n\n$$\nx\n$$\n\n{: id='eq:test', number=false }", "must support numbering"),
            ("# H\n\n### skipped", "cannot skip levels"),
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
                _, issues = parse_chapter(self.source, "正文\n\n" + text)
                self.assertEqual([i.location.line for i in issues], [3] * count)
                self.assertEqual(len({i.message for i in issues}), count)
        self.write("$x$ 和 $y$，`$$literal$$`\n\n$$\nx=1\n$$\n\n~~~\n$$x$$\n~~~")
        self.assertEqual(self.run_cli("check")[0], 0)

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
        self.assertIn("Corrupt or unsupported image", errors)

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
            ('[tables]\nstyle="Missing style"', "Word table style"),
            ('[equations]\nalignment="left"\nnumber_side="left"', "Equation and number"),
            (
                '[headings]\nnumbering="custom"\nlevels=[{size_pt=11, format="decimal", pattern="%2"}]',
                "must contain %1",
            ),
        )
        for config, message in cases:
            with self.subTest(config=config):
                profile.write_text("schema_version=1\n" + config + "\n", encoding="utf-8")
                status, error, _ = self.run_cli("check", "--profile", str(profile))
                self.assertEqual(status, 2)
                self.assertIn(message, error)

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
