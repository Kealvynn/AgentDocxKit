# 版式速查

版式是单独的 UTF-8 TOML。先看[带注释的起点](../assets/starter/layout.toml)，只写与基础值不同的字段。每个表头只写一次。合并配置时尤其注意 `headings.levels` 会整体替换。

## 把要求翻译成配置

| 任务要求 | 写入位置 | 验证 |
| --- | --- | --- |
| 左边距 3 cm | `[page]` 的 `left_cm = 3` | `evidence.sections` 中各节实际值 |
| 小四宋体，固定 20 磅 | `[body]` 用下方示例 | `evidence.styles.Normal` 与 Word 断行 |
| 一级标题黑体、居中、另页 | `[headings]` 设置字体，`levels` 第一项设置对齐和分页 | 标题样式、编号及 `word_layout.headings` |
| 代码用 10 磅 Consolas | `[typography]` 的 `code_font` 与 `code_pt` | 查看代码框内文字 |
| 题注在表格上方 | `[table_caption]` 的 `position = "above"` | 检查题注位置，另用清单控制同页检查 |
| 目录只收一级、正文从第 1 页起算 | `[contents]` 设置 `enabled = true`、`last_level = 1`，`[footer]` 设置 `start_page = 1` | 刷新后对照目录与页脚 |

~~~toml
schema_version = 1

[body]
east_asia_font = "宋体"
size_pt = 12
line_spacing_rule = "exact"
line_spacing = 20
~~~

常用字号按磅填写。二号 22，小二 18，三号 16，小三 15，四号 14，小四 12，五号 10.5，小五 9。改成 1.5 倍行距时同时设置 `line_spacing_rule = "multiple"` 和 `line_spacing = 1.5`。

## 默认行为与选择

默认版式使用 A4，页边距上下 2.54 cm、左右 3.18 cm。正文为宋体小四，1.5 倍行距，首行缩进 2 字符，段前段后 0 行，两端对齐。六级标题使用宋体加粗，一级三号居中另页，二级四号左对齐，三级起小四左对齐，依次自动编号为「一、」「1」「1.1」「1.1.1」「1.1.1.1」「1.1.1.1.1」。图表题注和表格文字使用宋体五号。题注居中，图题注位于图后且段后 0.5 行，表题注位于表前且段前 0.5 行。表格单元格默认水平和垂直居中。

`contents.enabled` 默认是字符串 `"auto"`。当目录范围从一级开始且正文有至少两个未设置 `toc=false` 的一级标题时生成目录。按标题统计，文件数和前置页不参与。可用布尔值 `true` 或 `false` 强制开关。目录默认收录一、二级，行距 1.3 倍。参考文献另页、无章号，按一级收录。正文页码五号居中，从 1 开始。图表题号和题名之间为两个空格。仅提供封面时使用封面样式，标题段前 96 磅，副标题段后 56 磅。

- 普通多章报告沿用默认值。短文若无需目录、页码和文献另页，分别设置 `contents.enabled = false`、`footer.page_numbers = false`、`references.new_page = false`。若章节也需连续，按[单篇版式](../assets/single-report/layout.toml)定义不带分页的层级。
- [实验版式](../assets/course-report/layout.toml) 使用“实验一”章号与一级目录。文献、页码和正文继承内置值。旧项目升级后先运行 `agentdocxkit check report.toml --format json --show-profile` 核对 `profile.effective`。
- 英文题注可写 `number_pattern = "Figure {n}"`。源稿仍使用 `fig:` 标识。章节标题、图片占位、目录和文献标题分别由对应配置控制。

## 标题编号

`headings.numbering` 可选 `none`、`decimal` 或 `custom`。选择 `decimal` 时，Word 按层级生成 `1`、`1.1` 等编号。`levels` 按顺序定义一至六级，传入时替换整个级别列表。选择 `none` 或 `decimal` 时，每级只需要 `size_pt`，此时 `format`、`pattern`、`suffix` 会被忽略。各模式都支持逐级设置对齐和段前分页。

每一级可选 `alignment` 和 `page_break_before`。省略对齐时使用 `headings.alignment`，省略分页时连续排版。已启用分页的标题和紧邻在它前面的 `{{page-break}}` 合并为一次分页。正文节的第一个标题在节起始页显示。

在 Markdown 标题块可分别设置 `number`、`toc` 和 `page_break_before`。`references.new_page` 控制参考文献另页，`references.toc_level` 设为 1–6 可把无章号的参考文献标题收录到目录，0 表示省略。`contents.line_spacing` 设置目录条目的倍数行距，0 沿用 Word 默认样式。封面标题的换行写在清单的 `cover.title`，正文字体和封面间距仍由版式控制。

自定义编号每级指定 `size_pt`、`format`、`pattern`。`pattern` 中的 `%1`、`%2` 等引用各级序号，必须包含本级序号，可引用上级。`suffix` 为 `space`、`nothing` 或 `tab`，省略时使用 `space`。支持 `decimal`、`decimalZero`、`lowerLetter`、`upperLetter`、`lowerRoman`、`upperRoman`、`chineseCounting`、`chineseCountingThousand` 和 `ideographDigital`。

```toml
schema_version = 1

[headings]
numbering = "custom"
levels = [
  { size_pt = 16, format = "upperRoman", pattern = "%1." },
  { size_pt = 13, format = "decimal", pattern = "%1.%2" },
]
```

上例一级标题编号为 `I.`、`II.`，第二章首个二级标题为 `II.1`。`%1` 沿用一级的罗马数字格式，不复制一级的句点、前缀和后缀。二级只写 `%2` 时逐章从 1 开始。课程示例将一级写为 `实验%1`，二级为 `%2`，三级为 `%2.%3`，于是实验二的第三个二级标题下依次显示 3.1、3.2。

页面宽高各不超过 55.88 cm，页边距和正文段前段后字段的数值范围为 0–400，页边距还须保留正文空间。Word 以 twip 存储页面尺寸，审计读数可能有约 0.001 cm 的舍入差异。指定目录行距时，目录样式清除正文首行缩进，每级增加一个正文字号的左缩进，页码右对齐并使用点引导符。

## 字段

页面和缩进长度使用厘米，字号和段间距使用磅，`*_lines` 使用行数。颜色写为六位 RGB 十六进制，例如 `"203040"`。横向对齐值是 `left`、`center`、`right` 或 `justify`。公式和表格本身使用前三种。

`typography.font` 和 `typography.east_asia_font` 提供全局西文和东亚字体。全局东亚字体留空时使用全局西文字体。支持角色字体的配置节可分别覆盖对应字体。例如在 `[headings]` 写 `east_asia_font = "黑体"`，标题文字及其自动编号就会采用该东亚字体。正文、题注、表格文字及其他角色各自继承全局值。`check --format json --show-profile` 会展开每个角色生效的字体。

在项目版式的 `[typography]` 中分别指定西文和东亚文字的校对语言。生成器将这两个值同时写入 Word 文档默认文字属性和主题字体语言。各语言的字体由 `font` 和 `east_asia_font` 控制，单独设置语言不会改写字体。不会根据正文自动切换语言。

<!-- profile-fields:start -->
| 配置节 | 可用字段 |
| --- | --- |
| `page` | `width_cm`、`height_cm`、`top_cm`、`bottom_cm`、`left_cm`、`right_cm` |
| `typography` | `language`、`east_asia_language`、`font`、`east_asia_font`、`math_font`、`code_font`、`code_pt`、`color`、`hyperlink_color`、`hyperlink_underline` |
| `body` | `font`、`east_asia_font`、`size_pt`、`line_spacing`、`line_spacing_rule`、`first_line_chars`、`alignment`、`before_pt`、`after_pt`、`keep_together` |
| `title` | `font`、`east_asia_font`、`size_pt`、`alignment`、`bold`、`line_spacing`、`line_spacing_rule`、`before_pt`、`after_pt` |
| `subtitle` | `font`、`east_asia_font`、`size_pt`、`alignment`、`bold`、`line_spacing`、`line_spacing_rule`、`before_pt`、`after_pt` |
| `headings` | `font`、`east_asia_font`、`numbering`、`levels`、`alignment`、`bold`、`before_lines`、`after_lines`、`keep_with_next` |
| `figure_caption` | `font`、`east_asia_font`、`number_pattern`、`separator`、`position`、`size_pt`、`alignment`、`bold`、`before_lines`、`after_lines`、`keep_with_object` |
| `table_caption` | `font`、`east_asia_font`、`number_pattern`、`separator`、`position`、`size_pt`、`alignment`、`bold`、`before_lines`、`after_lines`、`keep_with_object` |
| `code_caption` | `font`、`east_asia_font`、`number_pattern`、`separator`、`position`、`size_pt`、`alignment`、`bold`、`before_lines`、`after_lines`、`keep_with_object` |
| `code` | `fill_color`、`border_color`、`border_width_pt`、`padding_x_cm`、`padding_y_cm` |
| `tables` | `font`、`east_asia_font`、`style`、`alignment`、`cell_alignment`、`vertical_alignment`、`size_pt`、`borders`、`border_color`、`border_width_pt`、`padding_x_cm`、`padding_y_cm`、`autofit`、`repeat_header`、`header_bold`、`split_rows`、`keep_together`、`merge_first_column` |
| `figures` | `width_cm`、`alignment`、`placeholder`、`placeholder_color` |
| `equations` | `alignment`、`number_side`、`number_pattern` |
| `references` | `font`、`east_asia_font`、`heading`、`heading_size_pt`、`heading_alignment`、`heading_spacing_lines`、`number_pattern`、`new_page`、`toc_level`、`size_pt`、`alignment`、`indent_cm` |
| `footer` | `font`、`east_asia_font`、`page_numbers`、`size_pt`、`alignment`、`distance_cm`、`number_pattern`、`start_page` |
| `contents` | `enabled`、`title`、`first_level`、`last_level`、`line_spacing` |
| `cover` | `font`、`east_asia_font`、`logo_width_cm`、`title_size_pt`、`field_size_pt`、`title_before_pt`、`subtitle_after_pt` |
| `lists` | `indent_cm`、`hanging_cm`、`bullet`、`ordered_pattern` |
| `quotes` | `indent_cm`、`italic` |
| `rules` | `color`、`width_pt` |
<!-- profile-fields:end -->

### 常用数值约束

| 字段 | 类型 | 默认值 | 范围（含端点） |
| --- | --- | --- | --- |
| `tables.border_width_pt`、`code.border_width_pt` | 数值 | 0.5 | 0.125–12 |
| `code.padding_x_cm`、`code.padding_y_cm` | 数值 | 0.24、0.16 | 0–2 |
| `contents.first_level`、`contents.last_level` | 整数 | 1、2 | 1–6，起始级别不高于结束值 |
| `footer.start_page` | 整数 | 1 | 0 沿用前节页码，1–32767 从指定页码重排。仅显示页码时生效 |

用 `check --show-profile --format json` 查看合并后的全部实际值。

- 行距规则 `multiple` 以倍数计，`exact` 和 `at_least` 分别以磅为单位设置固定值与最小值。设置固定 20 磅时，在相应配置节写 `line_spacing_rule = "exact"` 和 `line_spacing = 20`。节标题、列表、引用块和参考文献采用正文行距。公式段落在正文采用固定值时使用最小值，以容纳较高的原生公式。`body.keep_together` 默认关闭。设为 `true` 时，Word 尽量将一个正文段落保留在同一页。它会影响继承正文样式的段落，可能增大页尾留白。复建时按[分页复核](troubleshooting.md#分页复核)对照每章起页。
- 题注的 `position` 为 `above` 或 `below`。`separator` 位于编号和题注正文之间。图表、代码清单、公式、参考文献和页码的 `number_pattern` 需要恰好一个 `{n}`。题注和正文引用使用相同的编号文案。`equations.number_side` 为 `left` 或 `right`，与公式的位置错开。`references.heading` 留空可隐藏标题。
- 表格 `style` 使用 Word 基础文档中存在的表格样式名，例如 `Table Grid` 或 `Normal Table`。`vertical_alignment` 为 `top`、`center` 或 `bottom`。`borders` 为 `style`、`none`、`grid` 或 `horizontal`。`style` 表示沿用所选 Word 样式的边框。行默认保持完整，表头默认跨页重复。
- 代码块使用可编辑的单格表格。`code` 控制单元格底色、外框及内边距，默认使用 `F6F7F9` 浅灰底和 `D1D5DB` 的 0.5 磅细边框。`typography.code_font` 和 `typography.code_pt` 控制代码字体和字号。
- Markdown 中显式的图片宽度、表格列宽、列对齐、`keep_together` 和 `merge_first_column` 覆盖相应的版式设置。`lists.ordered_pattern` 也使用一个 `{n}`。

## 默认文案与旧项目重建

旧稿使用英文图表编号和缺图提示时，把下面三项合并到项目版式对应的表中。保留已经定制的字段，不要重复声明表头。英文编号不改变 Markdown 标识和 Word 内部序列名。

~~~toml
schema_version = 1

[figure_caption]
number_pattern = "Figure {n}"

[table_caption]
number_pattern = "Table {n}"

[figures]
placeholder = "[Image placeholder]"
~~~

这些字段只恢复旧文案。即使文中没有图片，合并后的完整配置也会影响版式指纹。遇到 `DOCX_PROFILE_MISMATCH` 时先保留旧稿和原始配置，核对当时的工具版本及清单。若有原环境，先用它复验归档稿。以下命令假定合并后的版式名为 `legacy.toml`，从项目目录执行并另存副本。

~~~powershell
agentdocxkit check report.toml --profile legacy.toml --show-profile --format json
agentdocxkit build report.toml --profile legacy.toml -o rebuilt.docx
agentdocxkit refresh rebuilt.docx -o reviewed.docx
agentdocxkit audit reviewed.docx --source report.toml --profile legacy.toml --require-word
~~~

核对页码、目录、题注间距及参考文献分页。新版还有其他默认值变化，无法仅凭这三项保证旧指纹或分页一致。缺图提示仅用于草稿，严格验收前补齐本地图片。没有桌面 Word 时按[交付流程](workflow.md)单独报告结构检查结果。
