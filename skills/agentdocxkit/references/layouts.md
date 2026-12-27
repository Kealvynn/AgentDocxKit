# Layout reference

Use a separate UTF-8 TOML file. Start with the [annotated template](../assets/starter/layout.toml) and override only settings that differ from the defaults. Declare each table once. Supplying `headings.levels` replaces the entire list.

## Map requirements to settings

| Requirement | Setting | Verification |
| --- | --- | --- |
| 3 cm left margin | `left_cm = 3` in `[page]` | Actual values for each section in `evidence.sections` |
| 12 pt SimSun with exact 20 pt spacing | See `[body]` below | `evidence.styles.Normal` and wrapping in Word |
| Centered top-level SimHei headings on new pages | Set the font under `[headings]` and alignment and page break in the first `levels` entry | Heading styles, numbering and `word_layout.headings` |
| 10 pt Consolas code | `code_font` and `code_pt` in `[typography]` | Text inside code boxes |
| Captions above tables | `position = "above"` in `[table_caption]` | Verify placement and configure same-page checks separately in the manifest |
| Top-level TOC only, body starting at page 1 | Set `enabled = true` and `last_level = 1` in `[contents]` and `start_page = 1` in `[footer]` | Compare TOC and footer after refresh |

~~~toml
schema_version = 1

[body]
east_asia_font = "宋体"
size_pt = 12
line_spacing_rule = "exact"
line_spacing = 20
~~~

Enter sizes in points. Chinese Word sizes correspond to 二号 22, 小二 18, 三号 16, 小三 15, 四号 14, 小四 12, 五号 10.5 and 小五 9. For 1.5 spacing set both `line_spacing_rule = "multiple"` and `line_spacing = 1.5`.

## Defaults and alternatives

A4 pages have 2.54 cm top and bottom margins and 3.18 cm side margins. Body text uses justified 12 pt SimSun, 1.5 spacing, a two-character first-line indent and no extra paragraph spacing. All six heading levels use bold SimSun. Level one uses centered 16 pt on a new page. Level two uses left-aligned 14 pt and lower levels use left-aligned 12 pt. Numbering runs `一、`, `1`, `1.1`, `1.1.1`, `1.1.1.1` and `1.1.1.1.1`. Captions and table text use 10.5 pt SimSun. Figure captions appear centered below with half a line after. Table captions appear centered above with half a line before. Cells center text horizontally and vertically.

`contents.enabled` defaults to the string `"auto"`. A TOC appears when the range starts at level one and at least two top-level body headings allow inclusion. File count and front matter have no effect. Boolean `true` or `false` forces the choice. The default TOC includes levels one and two with 1.3 spacing. The unnumbered bibliography starts a new page and appears at level one. Centered 10.5 pt body page numbers start at 1. Two spaces separate figure and table numbers from titles. Generated cover styles give the title 96 pt before and the subtitle 56 pt after.

- Use defaults for typical multi-chapter reports. For short reports, disable the TOC, page numbers or bibliography page break with `contents.enabled = false`, `footer.page_numbers = false` or `references.new_page = false` respectively. For continuous chapters, define levels without page breaks as in the [single report layout](../assets/single-report/layout.toml).
- The [lab layout](../assets/course-report/layout.toml) uses `实验一` numbering and a one-level TOC. Bibliography, footer and body inherit defaults. Run `agentdocxkit check report.toml --format json --show-profile` and review `profile.effective` after changes.
- Use `number_pattern = "Figure {n}"` for English figure captions. Keep `fig:` IDs. Configure headings, image placeholders, TOC and bibliography titles separately.

## Heading numbering

`headings.numbering` accepts `none`, `decimal` or `custom`. Word generates hierarchical numbers such as `1` and `1.1` in decimal mode. Supply one to six ordered entries in `levels` to replace the list. For `none` or `decimal`, only `size_pt` is required per level. These modes ignore `format`, `pattern` and `suffix`. All modes support alignment and page breaks per level.

Optional `alignment` defaults to `headings.alignment`. Omitting `page_break_before` allows continuous flow. A heading break combines with an immediately preceding `{{page-break}}` into one break. The first heading of a body section appears on its starting page.

Markdown headings can override `number`, `toc` and `page_break_before`. Use `references.new_page` for bibliography breaks and `references.toc_level` from 1 to 6 to include an unnumbered bibliography heading, or 0 to omit it. `contents.line_spacing` sets the TOC spacing multiplier. Zero uses Word defaults. An [external DOCX cover](project.md#external-docx-cover) retains its paper, margins and styles independently of cover settings. Put generated cover title breaks in manifest `cover.title`. Body fonts and cover spacing remain layout settings.

Custom numbering requires `size_pt`, `format` and `pattern` at each level. Placeholders such as `%1` and `%2` reference level numbers. Include the current level and optionally its ancestors. `suffix` accepts `space` (default), `nothing` or `tab`. Supported formats are `decimal`, `decimalZero`, `lowerLetter`, `upperLetter`, `lowerRoman`, `upperRoman`, `chineseCounting`, `chineseCountingThousand` and `ideographDigital`.

```toml
schema_version = 1

[headings]
numbering = "custom"
levels = [
  { size_pt = 16, format = "upperRoman", pattern = "%1." },
  { size_pt = 13, format = "decimal", pattern = "%1.%2" },
]
```

The example yields `I.` and `II.` at level one and `II.1` for the first subheading of chapter two. `%1` inherits the Roman numeral format without punctuation, prefix or suffix. Using `%2` alone restarts at 1 per chapter. The lab uses `实验%1`, `%2` and `%2.%3`. Under the third subheading of lab two, the next level reads 3.1, 3.2.

Each page dimension is limited to 55.88 cm. Margins and body paragraph spacing values range from 0 to 400. Margins must leave usable space. Word stores dimensions in twips, so readings may differ by about 0.001 cm. Explicit TOC spacing clears the body first-line indent, adds one body font size of left indent per level and aligns page numbers to the right with dot leaders.

## Fields

Page dimensions and indents use centimeters. Font sizes and paragraph spacing use points. `*_lines` uses lines. Colors use six-digit hexadecimal RGB such as `"203040"`. Horizontal alignment accepts `left`, `center`, `right` or `justify`. Equations and tables use the first three.

`typography.font` and `typography.east_asia_font` set global Latin and East Asian fonts. An empty East Asian font falls back to the global Latin font. Override either font in supported role sections. For example, `east_asia_font = "黑体"` in `[headings]` applies to headings and their automatic numbering. Body, caption and table text inherit global values independently. Use `check --format json --show-profile` to inspect resolved fonts.

Set Latin and East Asian proofing languages separately in `[typography]`. Both values go into default Word text properties and theme font languages. Fonts remain controlled by `font` and `east_asia_font`. Language selection is independent of body content.

<!-- profile-fields:start -->
| Section | Available fields |
| --- | --- |
| `page` | `width_cm`, `height_cm`, `top_cm`, `bottom_cm`, `left_cm`, `right_cm` |
| `typography` | `language`, `east_asia_language`, `font`, `east_asia_font`, `math_font`, `code_font`, `code_pt`, `color`, `hyperlink_color`, `hyperlink_underline` |
| `body` | `font`, `east_asia_font`, `size_pt`, `line_spacing`, `line_spacing_rule`, `first_line_chars`, `alignment`, `before_pt`, `after_pt`, `keep_together` |
| `title` | `font`, `east_asia_font`, `size_pt`, `alignment`, `bold`, `line_spacing`, `line_spacing_rule`, `before_pt`, `after_pt` |
| `subtitle` | `font`, `east_asia_font`, `size_pt`, `alignment`, `bold`, `line_spacing`, `line_spacing_rule`, `before_pt`, `after_pt` |
| `headings` | `font`, `east_asia_font`, `numbering`, `levels`, `alignment`, `bold`, `before_lines`, `after_lines`, `keep_with_next` |
| `figure_caption` | `font`, `east_asia_font`, `number_pattern`, `separator`, `position`, `size_pt`, `alignment`, `bold`, `before_lines`, `after_lines`, `keep_with_object` |
| `table_caption` | `font`, `east_asia_font`, `number_pattern`, `separator`, `position`, `size_pt`, `alignment`, `bold`, `before_lines`, `after_lines`, `keep_with_object` |
| `code_caption` | `font`, `east_asia_font`, `number_pattern`, `separator`, `position`, `size_pt`, `alignment`, `bold`, `before_lines`, `after_lines`, `keep_with_object` |
| `code` | `fill_color`, `border_color`, `border_width_pt`, `padding_x_cm`, `padding_y_cm` |
| `tables` | `font`, `east_asia_font`, `style`, `alignment`, `cell_alignment`, `vertical_alignment`, `size_pt`, `borders`, `border_color`, `border_width_pt`, `padding_x_cm`, `padding_y_cm`, `autofit`, `repeat_header`, `header_bold`, `split_rows`, `keep_together`, `merge_first_column` |
| `figures` | `width_cm`, `alignment`, `placeholder`, `placeholder_color` |
| `equations` | `alignment`, `number_side`, `number_pattern` |
| `references` | `font`, `east_asia_font`, `heading`, `heading_size_pt`, `heading_alignment`, `heading_spacing_lines`, `number_pattern`, `new_page`, `toc_level`, `size_pt`, `alignment`, `indent_cm` |
| `footer` | `font`, `east_asia_font`, `page_numbers`, `size_pt`, `alignment`, `distance_cm`, `number_pattern`, `start_page` |
| `contents` | `enabled`, `title`, `first_level`, `last_level`, `line_spacing` |
| `cover` | `font`, `east_asia_font`, `logo_width_cm`, `title_size_pt`, `field_size_pt`, `title_before_pt`, `subtitle_after_pt` |
| `lists` | `indent_cm`, `hanging_cm`, `bullet`, `ordered_pattern` |
| `quotes` | `indent_cm`, `italic` |
| `rules` | `color`, `width_pt` |
<!-- profile-fields:end -->

### Common numeric limits

| Field | Type | Default | Inclusive range |
| --- | --- | --- | --- |
| `tables.border_width_pt`, `code.border_width_pt` | Number | 0.5 | 0.125–12 |
| `code.padding_x_cm`, `code.padding_y_cm` | Number | 0.24, 0.16 | 0–2 |
| `contents.first_level`, `contents.last_level` | Integer | 1, 2 | 1–6, first cannot exceed last |
| `footer.start_page` | Integer | 1 | 0 continues numbering, 1–32767 restarts at the given page. Applies only to visible numbers |

Inspect all resolved values with `check --show-profile --format json`.

- `multiple` uses a multiplier. `exact` and `at_least` specify fixed and minimum spacing in points. For fixed 20 pt set `line_spacing_rule = "exact"` and `line_spacing = 20` together. Section headings, lists, quotes and bibliography entries use body spacing. Equations use minimum spacing when body spacing is fixed to accommodate tall expressions. `body.keep_together` defaults to false. Enabling it asks Word to keep each body paragraph on one page, also affecting inherited styles and potentially increasing whitespace. Compare chapter starts during [pagination review](troubleshooting.md#pagination-review).
- Caption `position` accepts `above` or `below`. `separator` separates numbers from text. Figure, table, code, equation, bibliography and page `number_pattern` values require exactly one `{n}`. Captions and references share number text. Set `equations.number_side` to `left` or `right` away from the equation position. Leave `references.heading` empty to hide it.
- Choose an existing Word table `style` such as `Table Grid` or `Normal Table`. `vertical_alignment` accepts `top`, `center` or `bottom`. `borders` accepts `style`, `none`, `grid` or `horizontal`. The first inherits the chosen style's borders. Rows stay intact and headers repeat by default.
- Editable single-cell tables hold code. `code` sets fill, border and padding. Defaults include `F6F7F9` light gray fill and a 0.5 pt `D1D5DB` border. `typography.code_font` and `typography.code_pt` set the font and size.
- Markdown image widths, column widths and alignments, `keep_together` and `merge_first_column` override layout settings. `lists.ordered_pattern` also requires one `{n}`.

## English captions and image placeholders

Merge these settings into existing layout tables without repeating headers. Caption wording is independent of Markdown IDs and internal Word sequence names.

~~~toml
schema_version = 1

[figure_caption]
number_pattern = "Figure {n}"

[table_caption]
number_pattern = "Table {n}"

[figures]
placeholder = "[Image placeholder]"
~~~

Replace draft placeholders with local images before strict acceptance. The fingerprint includes the entire effective layout, even settings for unused content. For `DOCX_PROFILE_MISMATCH`, verify manifest and CLI profiles and repeat the [delivery workflow](workflow.md).
