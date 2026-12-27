import shutil
from dataclasses import fields
from typing import get_type_hints
from zipfile import ZipFile

from docx import Document
from report_support import ENGLISH_PROFILE, EXAMPLE, ROOT, SINGLE_PROFILE, ReportCase, part, xpath

from agentdocxkit.diagnostics import InputError
from agentdocxkit.domain.layout import Profile
from agentdocxkit.source.profiles import load_profile


class ProfilesTests(ReportCase):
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
        self.assertIn("Source 1.", "".join(xpath(memo, "//w:t/text()")))
        self.assertIn("Equation 1", xpath(memo, "//w:t/text()"))
        self.assertTrue(xpath(memo, "//w:p[w:pPr/w:pStyle/@w:val='ADKReferences']/w:pPr/w:numPr"))
        self.assertIn("Source %1.", xpath(part(self.output, "numbering"), "//w:lvlText/@w:val"))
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
                "/preceding-sibling::w:r/w:instrText[contains(., 'SEQ 公式')]",
            )
        )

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
        self.write("# Example\n\n![sample]()")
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

    def test_layout_reference_matches_declared_fields(self):
        reference = (ROOT / "skills" / "agentdocxkit" / "references" / "layouts.md").read_text(encoding="utf-8")
        table = reference.split("<!-- profile-fields:start -->\n", 1)[1].split("<!-- profile-fields:end -->", 1)[0]
        rows = []
        for section, group in get_type_hints(Profile).items():
            names = (setting.name for setting in fields(group))
            rows.append(f"| `{section}` | " + ", ".join(f"`{name}`" for name in names) + " |")
        self.assertEqual(table.splitlines()[2:], rows)
