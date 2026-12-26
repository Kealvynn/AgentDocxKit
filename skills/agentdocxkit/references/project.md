# 新建或接手报告

## 选择起点

| 任务 | 复制什么 | 在副本目录试运行 |
| --- | --- | --- |
| 新项目 | [starter 整个目录](../assets/starter/) | `agentdocxkit check report.toml --show-profile --format json` |
| 查询 Markdown 组合写法 | [single-report 整个目录](../assets/single-report/) | `agentdocxkit build report.md --profile layout.toml -o sample.docx` |
| 跑通多章节交付 | [course-report 整个目录](../assets/course-report/) | `agentdocxkit build report.toml -o sample.docx` |

已有项目直接沿用原稿和目录。实例中的数据、来源、实验章号与检查阈值只用于演示。新建项目时复制到空目录，避免改动已安装的 Skill。用 PowerShell 从当前项目的父目录执行以下示例，先将 `$skill` 指向实际 Skill 路径。

~~~powershell
$skill = Join-Path $HOME '.agents/skills/agentdocxkit'
if (Test-Path ./report) { throw '请选择新的项目目录' }
Copy-Item -LiteralPath "$skill/assets/starter" -Destination ./report -Recurse
Set-Location ./report
agentdocxkit check report.toml
~~~

[骨架清单](../assets/starter/report.toml) 已关联[版式](../assets/starter/layout.toml)和[第一章](../assets/starter/chapters/01.md)。替换标题和正文。第二章写入 `chapters/02.md` 后，把它追加到 `sources`。仅创建文件不会自动合稿。交付前搜索所有源稿和配置中的 `【待填`，它是普通文字，结构审计不会拦截。

## 外部 DOCX 封面

复制 [course-report](../assets/course-report/) 整个目录，以 [external.toml](../assets/course-report/external.toml) 为入口。用 Word 编辑 [cover.docx](../assets/course-report/cover.docx)，保存后关闭。预检与导入使用同一目标语言和主题设置。若缺少主题字体或样式依赖，请在 Word 中补齐封面依赖或指定明确字体，并复核导入后的显示。清单中仅保留以下封面配置，路径相对清单。不要同时声明 title、subtitle、fields、logo 或 logo_alt，即使值为空。

```toml
[cover]
docx = "cover.docx"
```

支持单节单页、静态文字、编号、表格、嵌入式行内图片及静态页眉页脚。先移除手动分页、段前分页、域（包括日期和页码）、链接、浮动图、文本框、修订、批注和宏。不要把整页截图代替可编辑内容。

```powershell
agentdocxkit check external.toml
agentdocxkit build external.toml -o draft.docx
agentdocxkit refresh draft.docx -o final.docx
agentdocxkit audit final.docx --source external.toml --require-word
```

封面作为独立首节导入。改动请回到源封面，再执行以上步骤。静态检查无法确定是否溢出。严格验收后还需同机对照换行、图标、表格、页眉页脚和第二页。详见[交付流程](workflow.md)。

## 组装封面、摘要和正文

下面展示扩展后的完整清单。先创建列出的文件，按项目删去不需要的部分。清单根字段写在第一个表头之前。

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

- 输出顺序为封面、前置源稿、目录、正文。封面可加本地 `logo` 和 `logo_alt`。信息字段加 `value` 可预填。验收逐行核对字段标签、预填值及校标内容。留空的字段可在 Word 中填写，请只替换下划线并保留标签和两个分隔空格。手填内容不在清单内，重建时不会保留。
- 前置标题默认无编号、不入目录。需要时在标题后空一行加 `{: toc=true }`。前置页隐藏页码，正文默认从 1 开始。参考文献放在全文最后。启用目录时，至少有一个标题在收录级别内并允许入目录，或有带标题并指定 `references.toc_level` 的参考文献块。文献标题的目录级别独立于普通标题范围。
- 没有封面时，文档标题和副标题可以放在第一份源稿的元数据中。自动封面使用清单标题，外部封面保留原文档版面。不要再插入一套手写页码、目录或章号。
- 命令行路径相对当前目录。清单中的文件路径相对清单。图片和文件链接相对所在 Markdown。例如 `chapters/01.md` 使用项目根目录的 `images/a.png` 时写 `![说明](../images/a.png)`。
- `--profile` 优先于清单 `profile`。两者都省略时用内置版式。单篇 Markdown 旁边的同名版式不会自动载入。

## 把验收条件写入清单

只在有明确要求时添加以下字段。把它们合并到 `report.toml` 的同一个表中，在 [Word 验收](workflow.md)时生效。不要把验收条件写入版式。

~~~toml
[layout_checks]
paragraph_min_lines = 4
paragraph_max_lines = 6
section_heading = "实验内容"
section_max_pages = 5
~~~

- `paragraph_min_lines` 和 `paragraph_max_lines` 按 Word 的实际换行检查正文中有文字的普通叙述段落，包含其中的行内公式和引用。封面、摘要、目录、标题、列表、独立公式、图表题注、代码框和表格单元格各用自己的排版规则。
- `min_pages`、`max_pages` 检查包含前置页的总页数。按 Markdown 标题原文设置 `section_heading` 和 `section_max_pages`，仅检查正文每处同名区段，排除前置稿，计入首末页。`heading_new_page_levels` 检查指定级别标题之前同页是否已有正文内容。
- `blank_pages` 检查正文空白页。`table_splits` 检查数据表跨页。`captions_same_page` 检查题注完整落在所属图表相邻的一页，例如跨页表格的上方题注应贴首行。
- 同时设置 `sparse_page_max_words` 和 `sparse_page_max_paragraphs` 可提示稀疏正文页。词数按 Word 统计，段落数指叙述段落。提示用于人工判断图页、收尾页或图序问题。

默认只在上述可选规则中开启 `blank_pages`。未规定的数值条件省略，显式阈值为 1–10000 的整数。标题级别为 1–6。例如 `heading_new_page_levels = [1]` 只检查章首位置，另起页的设置见[标题编号](layouts.md#标题编号)。

## 分章修订与复建说明

保留清单、源稿、版式、图片和可复现的构建命令。每次调整章序后，用整份清单检查跨章链接、图表编号和正文引用。提交前将 Word 中的必要改动回写源稿，无法回写的内容单列说明。

为关键图表记录输入数据或指标文件、生成命令、样本范围、划分、实际样本数、统计口径和所用权重。能取得时记录权重版本或校验值，并说明掩码、推理参数和指标聚合方式。正文给出归档分数的来源，单独注明独立复算使用的输入、输出和结果。缺少真值或完整量化评价的样例以定性观察表述，注明选择范围和典型失败情形。

可采用「归档记录中的得分为……」「在相同划分及权重下复算得到……」「无真值的样图中观察到……」等表述，并在相应句子旁注明记录或样例范围。
