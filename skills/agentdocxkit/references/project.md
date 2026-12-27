# Start or take over a report

## Choose a starting point

| Task | Copy the entire directory | Run in the copy |
| --- | --- | --- |
| New project | [starter](../assets/starter/) | `agentdocxkit check report.toml --show-profile --format json` |
| Explore Markdown features | [single-report](../assets/single-report/) | `agentdocxkit build report.md --profile layout.toml -o sample.docx` |
| Test multi-chapter delivery | [course-report](../assets/course-report/) | `agentdocxkit build report.toml -o sample.docx` |

Keep the original sources and directory structure for existing projects. Sample data, citations, lab numbers and thresholds are illustrative. For new projects, copy the files to an empty directory to protect the installed Skill. Run PowerShell in the parent directory and adjust `$skill` to the actual installation path.

~~~powershell
$skill = Join-Path $HOME '.agents/skills/agentdocxkit'
if (Test-Path ./report) { throw 'Choose a new project directory' }
Copy-Item -LiteralPath "$skill/assets/starter" -Destination ./report -Recurse
Set-Location ./report
agentdocxkit check report.toml
~~~

The [starter manifest](../assets/starter/report.toml) links the [layout](../assets/starter/layout.toml) and [first chapter](../assets/starter/chapters/01.md). Replace the title and body. After creating `chapters/02.md`, append it to `sources` to include it. Search all sources and settings for `【待填` before delivery. Structural checks treat these markers as ordinary text.

## External DOCX cover

Copy the entire [course-report directory](../assets/course-report/) and use [external.toml](../assets/course-report/external.toml). Edit [cover.docx](../assets/course-report/cover.docx) in Word, save and close it. Preflight and import use the same target language and theme. Restore missing theme fonts or style dependencies in Word, or specify explicit fonts and review the imported result. Use only the following cover settings. Resolve the path relative to the manifest. Omit title, subtitle, fields, logo and logo_alt even when empty.

```toml
[cover]
docx = "cover.docx"
```

Use a single page and section with static text, numbering, tables, embedded inline images and static headers and footers. Remove manual page breaks, page breaks before paragraphs, fields (including dates and page numbers), links, floating images, text boxes, tracked changes, comments and macros. Keep the cover editable and avoid full-page screenshots.

```powershell
agentdocxkit check external.toml
agentdocxkit build external.toml -o draft.docx
agentdocxkit refresh draft.docx -o final.docx
agentdocxkit audit final.docx --source external.toml --require-word
```

The cover becomes a separate first section. Edit the original cover and repeat these steps for each revision. Static checks cannot detect overflow. After strict acceptance, compare wrapping, logos, tables, headers, footers and page two on the same machine. See the [delivery workflow](workflow.md).

## Assemble the cover, abstract and body

Create the listed files and remove unnecessary sections from this complete example. Put root keys before the first TOML table.

~~~toml
schema_version = 1
profile = "layout.toml"
front_sources = ["chapters/00-abstract.md"]
sources = [
  "chapters/01.md",
  "chapters/02.md",
  "chapters/03-references.md",
]

[cover]
title = "主标题\n第二行"
subtitle = "课程报告"
fields = [{ label = "姓名" }, { label = "日期" }]
~~~

- Output order is cover, front matter, TOC and body. Add a local `logo` and `logo_alt` if needed. Supply `value` to prefill a field. The audit checks labels and values in order and verifies logo content. In Word, replace only the underscores in blank fields. Keep labels and both separator spaces. Rebuilding discards manual entries outside the manifest.
- Front headings default to unnumbered and excluded from the TOC. To include one, leave a blank line after it and add `{: toc=true }`. Front pages hide page numbers and the body starts at 1 by default. Place the bibliography last. An enabled TOC needs an eligible heading in range or a titled bibliography with `references.toc_level` set. The bibliography level is independent of the heading range.
- Without a cover, put the document title and subtitle in the first source file's metadata. Generated covers use the manifest title. External covers retain their layout. Avoid manual page numbers, tables of contents and chapter numbers.
- Resolve CLI paths against the working directory, manifest paths against the manifest and image or file links against their Markdown file. In `chapters/01.md`, use `![Description](../images/a.png)` for `images/a.png` in the project root.
- `--profile` overrides manifest `profile`. Omitting both selects the built-in layout. A matching layout beside a single Markdown file requires explicit selection.

## Define acceptance criteria in the manifest

Add only explicit requirements. Merge these fields into a single table in `report.toml` for [Word acceptance](workflow.md). Keep them separate from layout settings.

~~~toml
[layout_checks]
paragraph_min_lines = 4
paragraph_max_lines = 6
section_heading = "实验内容"
section_max_pages = 5
~~~

- `paragraph_min_lines` and `paragraph_max_lines` use Word's actual line wrapping for narrative body paragraphs containing text, including inline equations and references. Covers, abstracts, TOCs, headings, lists, display equations, captions, code boxes and table cells follow separate rules.
- `min_pages` and `max_pages` include front pages. Set `section_heading` to the exact Markdown heading and pair it with `section_max_pages`. Each matching body section counts both endpoints and excludes front matter. `heading_new_page_levels` checks for preceding body content on the same page as headings at those levels.
- `blank_pages` detects blank body pages. `table_splits` checks data tables across pages. `captions_same_page` checks that each entire caption shares a page with the adjacent part of its object. An upper caption on a split table should stay with the first row.
- Set both `sparse_page_max_words` and `sparse_page_max_paragraphs` to flag sparse body pages. Word counts words. Paragraph counts cover narrative text. Review pages dominated by figures, chapter endings and possible figure ordering problems manually.

Only `blank_pages` is enabled by default among these checks. Omit unspecified thresholds. Explicit thresholds are integers from 1 to 10000 and heading levels run from 1 to 6. For example, `heading_new_page_levels = [1]` checks only chapter starts. See [heading numbering](layouts.md#heading-numbering) for page breaks.

## Revise and reproduce multi-file reports

Keep the manifest, sources, layout, images and reproducible build commands. After reordering chapters, check links, numbering and references against the full manifest. Before delivery, transfer necessary Word edits back to source and document any exceptions.

For key figures and tables, record input data or metric files, generation commands, sample scope, split, actual sample count, statistical conventions and weights. Record weight versions or checksums when available. Describe masks, inference parameters and metric aggregation. Cite archived scores and separately identify inputs, outputs and results of independent calculations. For samples without ground truth or complete quantitative evaluation, report qualitative observations, selection criteria and typical failures.

Use wording such as “The archived score was…”, “Recalculation with the same split and weights yielded…” or “In samples without ground truth, we observed…”. Cite the record or sample range beside each statement.
