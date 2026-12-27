import json
import shutil
from unittest.mock import patch

from docx import Document
from report_support import EXAMPLE, ReportCase, part, xpath


class RenderTests(ReportCase):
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
        self.assertIn("Duplicate ID fig:second", errors)

    def test_publish_preserves_a_concurrent_output(self):
        self.write("Replacement")

        def concurrent_write(_ready, stream):
            stream.write(b"new file")
            self.output.write_bytes(b"other writer")

        with patch("agentdocxkit.pipeline.render", concurrent_write):
            status, _, result = self.run_cli("build", "--format", "json")
        self.assertEqual(status, 1)
        self.assertEqual(json.loads(result)["diagnostics"][-1]["code"], "OUTPUT_EXISTS")
        self.assertEqual(self.output.read_bytes(), b"other writer")
        self.assertFalse(list(self.root.glob(".adk-*")))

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
