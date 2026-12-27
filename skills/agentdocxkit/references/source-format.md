# Markdown syntax and Word fields

Use UTF-8. Give targets stable IDs and cite them with `[@type:key]`. Start each key with a lowercase ASCII letter, followed by lowercase letters, digits, hyphens or underscores. Keys must be unique within each type across the assembled report. Keep keys when moving figures, tables or chapters. The generator supplies numbers and reference text.

## Complete example

Save this example as `report.md`. Replace the illustrative bibliography entry with a verified source. See the next section for images.

~~~~markdown
# 误差分析

数据见 [@tab:results]，用 [@eq:diff] 定义的差值检验 [@code:calc] 的输出。定义来源见 [@ref:spec]。

| 期望值 | 实测值 |
| ---: | ---: |
| 10 | 12 |

{: id="tab:results", caption="一次测量的输入" }

$$
d = x - x_0
$$

{: id="eq:diff" }

~~~python
print(12 - 10)
~~~

{: id="code:calc", caption="复算差值" }

::: references
- {#ref:spec} 演示用测量约定（此处替换为真实文献）。
:::
~~~~

Leave a blank line between a target block and its attributes. Use inline TOML key-value pairs on one line. Figures, tables and code blocks with IDs require captions. Display equations are numbered by default. To disable numbering use `{: number=false }` and remove the ID. Put the bibliography last, one entry per line in numbering order.

In Chinese Word, open References → Cross-reference and choose `图` for figures, `表` for tables or `代码` for code, even with English captions. Find equations under `公式` or select Bookmark → `公式1` → Bookmark text for just the parenthesized number. For bibliography entries select Numbered item → Paragraph number. The list style supplies brackets. Press Ctrl+A and F9 after rearranging items. Equation bookmark names follow build order and survive manual moves while number fields update on refresh. Always use stable IDs in Markdown.

Refresh cannot convert legacy English sequences or bibliography sequence fields. Rebuild from source, refresh a copy and review manual edits separately.

## Images and tables

~~~markdown
处理过程见 [@fig:flow]。

![输入、检查和输出的先后关系](flow.png)

{: id="fig:flow", caption="处理流程", width_cm=12 }
~~~

- Give each image its own paragraph and plain alt text inside brackets. Put equations, links and references in the caption. Prefer local PNG or JPEG paths relative to the current chapter. Supply missing paths before delivery. Body images and cover logos retain their aspect ratio. If either dimension rounds to zero in Word EMUs, `IMAGE_SIZE_INVALID` indicates that you should increase the width or adjust the image proportions.
- Pipe tables allow 63 columns. Split wider tables by column and repeat identifying columns. Match the header width. Leading or trailing full-width and nonbreaking spaces add no columns. Missing cells are padded and extra cells trigger an error. Escape pipes as `\|` even inside inline code.
- Set `widths_cm=[4, 10]` after a table with one width per column within the available total. Use `merge_first_column=true` to merge subsequent blank cells in the first column and `keep_together=true` for small tables that fit on one page.
- The [single report](../assets/single-report/report.md) illustrates citations in figure captions, first-column merges and column alignment. Alignment markers and block attributes override layout settings.

## Equations and code

Write inline math as `$x_i$` and literal dollar signs as `\$`. Put each display `$$` delimiter on its own line. Use a separate block and ID for each numbered equation as in [two consecutive equations](../assets/course-report/01-sampling.md). Forced breaks with `\\` inside an equation are unsupported. Check whether a multiline system can be written on one line before changing grouping or numbering.

- Use `\mathrm{CO_2}` and `\mathrm{\alpha}` for upright math that preserves subscripts and symbols. `\text{CO_2}` produces literal text.
- Both `\sin x^2` and `\sin{x^2}` square x. Write complex arguments as `\sin(x+y)` or group them with braces.
- For addition or subtraction within sums or integrals, use `\sum_{i=1}^n (a_i+b_i)` or explicit braces. Match parentheses and brackets in function and summation arguments.

The LaTeX subset supports scripts, Greek letters, fractions, roots, integrals, sums, delimiters and common functions. Each equation permits 16384 characters. Run `check` on actual expressions. Rewrite unsupported commands equivalently and verify symbols.

Whitespace-only paragraphs are ignored, including full-width spaces, &nbsp; entities and inline code containing only spaces. Body spaces and fenced code indentation are preserved. Headings and link labels require visible content.

Fenced code becomes an editable single-cell table. Omit attributes to skip the caption. Equations and references appear literally inside inline and fenced code. Body text supports bold, italics, quotes, nested lists and links. HTML and footnotes are unsupported.

## Headings, links and page breaks

At the start of a single file, enclose TOML `title` and `subtitle` between standalone `+++` lines. See the [single report](../assets/single-report/report.md). Use one to six hash marks within the layout's defined depth. Start numbered headings at level one without skipping levels.

~~~markdown
# 附录

{: number=false, toc=false, page_break_before=true }
~~~

`number=false` disables only numbering. `toc=false` removes the outline level and usually hides the heading in navigation. Front headings default to unnumbered and excluded from the TOC. Put `{{page-break}}` on a separate line for a manual break. Omit it when the heading already starts a page.

Use `[text](#heading-id)` within a file. Heading IDs trim surrounding whitespace, apply Unicode case folding (Straße → strasse), retain letters, digits, underscores, whitespace and hyphens, then collapse whitespace to single hyphens. Whitespace exposed at the end after punctuation removal leaves a trailing hyphen. Empty IDs become `heading` and duplicates in a file gain `-1`, `-2` and so on. Use `[text](chapter.md#heading-id)` for another chapter in the manifest. Empty targets and a lone `#` are invalid. Cross-file URLs with query strings are file links without heading checks. Resolve images and relative file links against their Markdown files.

Use ordinary links between chapters and field references for dynamic numbers. Enclose paths with spaces as in `[Data](<First chapter.md#data>)`. Show unsupported syntax such as `file:` inside code blocks.
