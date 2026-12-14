# 构建与交付验收

## 把任务规范映射到版式

逐项记下要求、适用角色、配置值和验收方式。采用基础值时也记下具体值。任务要求相互冲突或涉及当前能力边界时，按对交付的影响集中确认。

| 示例要求 | 配置 | 检查方法 |
| --- | --- | --- |
| 页面左右各 2 cm | `page.left_cm` 和 `page.right_cm` 均为 2 | `audit` 的 `evidence.sections` 实际页面值 |
| 正文宋体小四，固定值 20 磅 | `typography.east_asia_font = "宋体"`、`body.size_pt = 12`、`body.line_spacing_rule = "exact"`、`body.line_spacing = 20` | `audit` 的 `evidence.styles.Normal` 实际字体、字号与行距 |
| 代码清单置于代码上方，可在正文引用 | `code_caption.position = "above"`，源稿声明代码标识并引用 | 核对 `Listing` 序列、`REF` 域和 Word 中的题注位置 |

页边距、字号等检查项的实际结构化值位于 `audit` JSON 的 `evidence` 中。图表显式宽度或 GFM 表格列对齐还须查看源稿中的覆盖值；成品的题注位置、分页和字体显示用 Word 检查。

## 项目清单

对单篇稿件直接传入 Markdown。对已有分章稿，按正文顺序把章节写入项目清单。修改时回到对应章节的 Markdown，保留稳定标识和该文件的资源路径。摘要等前置源稿放入 `front_sources`。

```toml
schema_version = 1
front_sources = ["章节/00-摘要.md"]
sources = ["章节/01-正文.md", "章节/02-参考文献.md"]
profile = "版式.toml"
```

命令行输入路径以当前工作目录为基准。清单中的 `sources` 和 `profile` 路径以清单所在目录为基准。每一章的图片和相对链接从该章所在目录解析。文档标题和副标题放在合并后的第一份源稿（有 `front_sources` 时即第一份前置稿）。无封面时标题先于摘要和目录，有封面时以封面标题、副标题为准，文档属性标题也取封面标题，参考文献放在全文最后。图、表、公式和文献标识在整篇文档范围内有效。

`profile` 可省略。命令行的 `--profile` 优先于清单中的版式，随后使用内置基础版式。`-o` 指定实际输出位置。

先用 `agentdocxkit check 报告.toml --format json --show-profile` 核对源稿和合并后的版式。修改集中在源稿和 TOML，验收时使用新生成的副本。

单篇 Markdown 或命令行覆盖清单版式时，三个读取源稿的命令共用同一版式。以下输出均为专用生成件，只有确认可覆盖时才用 `--force`。每步检查退出码，失败即停止，避免误验上次留下的副本。

```powershell
agentdocxkit check report.md --profile layout.toml --format json
if ($LASTEXITCODE) { throw "源稿检查失败" }
agentdocxkit build report.md --profile layout.toml -o draft.docx --force --format json
if ($LASTEXITCODE) { throw "构建失败" }
agentdocxkit refresh draft.docx -o review.docx --force --format json
if ($LASTEXITCODE) { throw "刷新未完成" }
agentdocxkit audit review.docx --source report.md --profile layout.toml --require-word --format json
```

## 诊断和交付

命令参数通过解析后，`--format json` 在标准输出写一个对象。四项命令默认使用顶层 `status = "ok"` 或 `"error"`。`schema_version` 为诊断协议版本，`tool_version` 为 CLI 版本。`refresh` 的新版协议为 2，具体状态及计数在 `word_refresh`，成功路径在 `output`。需要原有协议的调用方可以传入 `refresh --json-version 1`。

- `check` 和 `build` 的 `profile.path` 表示所选文件，空值表示使用随包版式。`profile.fingerprint` 标识有效版式。加 `--show-profile` 后，`profile.effective` 展开配置值，以便核对任务要求。未能加载版式时可能没有有效值。
- `check` 和 `build` 的 `diagnostics` 带有文件、行号、错误码和严重级别。按错误码修复输入。检查 `FIGURE_PLACEHOLDER` 和 `LITERAL_CITATION` 警告，判断是否需要补图或把手写数字引用替换为文献标识。草稿可在存在警告时构建。
- `audit` 的 `evidence` 给出各节页面与页边距、主要段落样式中直接声明的属性、对象计数、各类域及序列数量，并检查正文和页眉页脚中的域、书签、图片和链接关系，解码内嵌图片，并核对正文表格网格与行属性。外部链接只检查关系，目标网站的可访问性由作者确认。尺寸以厘米或磅表示，行距按对应规则取倍数或磅值。它可在安装 CLI 的环境中运行。
- `audit --source` 对照成品的实际章节范围和块顺序、段落和嵌套列表文字、题注、表格单元格、代码原文、图片文件摘要、公式文字和主要运算结构、文献条目、引用目标与顺序、序列域类型与数量，以及带标识目标范围内的序列域。`evidence.source_comparison` 提供计数，章节缺失或换序会报告源文件。旧生成件可以单独做结构审计。若旧表格的 `cantSplit` 触发 `DOCX_TABLE_SPLIT_VALUE`，请用新版重建。用分章清单验收交付时请先从源稿重建，以便获得章节范围。
- 某章缺失时，`check` 继续报告其他可读取章节的独立错误。补齐源稿后再核对全局交叉引用。
- 返回码 `0` 表示所执行的检查通过，`2` 表示输入、结构或排版要求有问题，也用于严格模式下 Word 检查跳过。`1` 表示读写、渲染或 Word 操作失败。使用 `--force` 可替换指定的已有生成件。

目标文件已存在时，`build` 返回 `OUTPUT_EXISTS`，`refresh` 返回 `word_refresh.status = "error"` 并在 `reason` 说明原因。两者均退出 1，保留原文件。优先改名，例如 `agentdocxkit build report.toml -o draft-02.docx`。只有确认旧文件是可再生的生成件时才用 `agentdocxkit build report.toml -o draft.docx --force` 或 `agentdocxkit refresh draft.docx -o review.docx --force`。刷新输入与输出始终分开。

保留 Markdown、TOML、分章清单和资源路径。交付前抽查引用文字、跳转目标和页脚。

## 课程报告的前置页和实际排版

[课程报告示例](../assets/course-report/report.toml) 包含封面、摘要、目录、两章正文、附录和参考文献。清单的 `[cover]` 支持 `title`（可含换行）、`subtitle`、可选的本地 `logo` 和 `logo_alt`，以及含 `label` 和可选 `value` 的 `fields`。校标路径相对于清单，空值可在 Word 中填写。`front_sources` 按顺序放在封面与目录之间，标题默认无章号，也可用 `{: toc=true }` 收录到目录。封面、前置源稿和目录隐藏页码，正文用 `footer.page_numbers = true` 和 `footer.start_page = 1` 重新起算。

先把整个 `assets/course-report` 复制到可写工作目录，保留第一章引用的 `sampling.png`，在副本内运行。修订阶段用 `agentdocxkit check report.toml --show-profile --format json`。只覆盖下列可再生文件。

```powershell
agentdocxkit build report.toml -o report-built.docx --force --format json
if ($LASTEXITCODE) { throw "构建失败" }
agentdocxkit refresh report-built.docx -o report-review.docx --force --format json
if ($LASTEXITCODE) { throw "刷新未完成" }
agentdocxkit audit report-review.docx --source report.toml --require-word --format json
if ($LASTEXITCODE) { throw "严格验收未通过" }
```

原样示例在刷新时应得到 6 个 SEQ 域（2 条公式及图、表、代码、文献各 1 项）、7 个 REF 域和 1 个目录。核对附录中代码生成的两组样本数为 10 和 5，图片起点为 0 秒，终点 1 秒不取样。附录单独分页且不入目录，参考文献无章号并入目录。页码以当前机器重新分页结果为准。遇到 `HEADING_NOT_FOUND` 时对照源文件和提示，跨章引用用 `[对照条件](01-sampling.md#对照条件)`。有空格的路径用尖括号包住整个目标，如 `[对照条件](<第一 章.md#对照条件>)`。

每次修订后，从 Markdown 和 TOML 重建待验收稿。`refresh` 在独立副本中更新正文交叉引用和整个目录，等待分页稳定后保存。手工刷新时，先复制待验收稿，再在 Word 中用 `Ctrl+A`、`F9` 刷新正文域，右键目录选择「更新整个目录」，保存并关闭。刷新后核对结构，再运行只读的 Word 排版检查。

`refresh` 和 `audit --word` 或 `audit --require-word` 共用 `--word-timeout SECONDS`。默认等待 90 秒，接受大于 0 且不超过 86400 的秒数，可按长文档实际刷新耗时调整。超时后最多额外预留 5 秒关闭文档和 Word。若 COM 调用卡死，可能仍有残留实例。先检查弹窗和诊断中的暂存目录，避免直接结束所有 Word 进程。

缺少 Windows PowerShell 或桌面 Word 时，在构建后执行 `agentdocxkit audit report-built.docx --source report.toml --format json`。单篇稿沿用对应的源稿与版式参数。只报告结构和内容结果，列明目录、交叉引用、页码刷新及实排待验。`refresh` 的 `skipped` 返回 1，顶层为 `error`，不会发布新副本。超时先检查弹窗、临时目录和占用，勿批量关闭 Word。

### Windows 受限工作区

低完整性进程也可能无法向普通用户目录 `build`。出现 `OUTPUT_PERMISSION` 时检查输出目录写权限和目标文件占用，选择可写目录或在正常用户环境重新构建。

`refresh` 和实排审计在启动 Word 之前检查进程完整性。遇到 `Low integrity process` 时，本次操作为 `skipped`，没有启动 Word。先在普通用户终端检查 `Get-Command agentdocxkit` 的路径。即使终端本身正常，受限目录内的 `.venv` 启动器也可能让子进程以低完整性运行。可用 `icacls .` 和 `icacls .\.venv\Scripts\python.exe` 检查是否标有 Low Mandatory Level。

在授权的桌面用户环境中使用工作区外正常安装的 CLI。只对可信的本地源稿构建，直接把构建稿和刷新副本输出到用户指定的普通文档目录。源稿和资源可留在项目内。重新执行完整流程，核对严格审计状态。无可用环境时报告未实排，不自动提权或更改目录权限。

若 Word 提示“来自 Internet”，可在 Windows PowerShell 对原件和副本分别运行 `Get-Item -LiteralPath .\draft.docx -Stream *`。存在 `Zone.Identifier` 时，用 `Get-Content -LiteralPath .\draft.docx -Stream Zone.Identifier` 核对来源区域。主文件哈希相同也可能有不同的来源标记。单独记录受保护视图与工作文件错误，勿自动解除阻止、修改信任位置或关闭安全保护。

项目清单可省略 `[layout_checks]`。Word 检查默认开启 `blank_pages = true`，`table_splits` 和 `captions_same_page` 默认关闭，省略数值阈值时关闭对应检查，显式设置的整数阈值范围为 1–10000，标题级别为 1–6。按任务合并到现有表，例如要求普通段落 4–6 行、每个实验内容区段最多 5 页时使用以下值。

```toml
[layout_checks]
paragraph_min_lines = 4
paragraph_max_lines = 6
section_heading = "实验内容"
section_max_pages = 5
```

- `paragraph_min_lines` 和 `paragraph_max_lines` 按 Word 的实际换行检查正文中有文字的普通叙述段落，包含其中的行内公式和引用。封面、摘要、目录、标题、列表、独立公式、图表题注、代码框和表格单元格各用自己的排版规则。
- `min_pages`、`max_pages` 检查包含前置页的总页数。按 Markdown 标题原文设置 `section_heading` 和 `section_max_pages`，仅检查正文每处同名区段，排除前置稿，计入首末页。`heading_new_page_levels` 检查指定级别标题之前同页是否已有正文内容。
- `blank_pages` 检查正文空白页。`table_splits` 检查数据表跨页。`captions_same_page` 检查题注完整落在所属图表相邻的一页，例如跨页表格的上方题注应贴首行。
- 同时设置 `sparse_page_max_words` 和 `sparse_page_max_paragraphs` 可提示稀疏正文页。词数按 Word 统计，段落数指叙述段落。提示用于人工判断图页、收尾页或图序问题。

有源稿定位时，诊断给出 Markdown 路径和行号。`page` 是从文件第一页起计的物理页码，`display_page` 是从所在节的起始值取到的打印页码。配置了封面、摘要和目录时，正文打印第 1 页可能是物理第 4 页。

`evidence.structure_status` 记录结构检查结果。`evidence.word_layout.status` 记录实际排版结果。`passed` 表示已通过，`failed` 时查看 `issues`，`skipped` 表示桌面 Word 不可用，`error` 表示检查过程出错。Word 不可用时，报告结构结果和待完成的 Word 检查。可用 `--word` 尝试运行，必须验收的任务用 `--require-word`，跳过也会返回失败。

正式交付还要核对以下证据。

- `evidence.source_comparison` 存在，`matched_chapters` 等于 `expected_chapters`，并与清单中有内容的章节数一致。
- `evidence.profile.fingerprint` 与构建输出的 `profile.fingerprint` 相同。0.5.4 起在 DOCX 核心属性 identifier 保存有效版式摘要，审计读为 `evidence.profile.build_fingerprint`。旧稿缺少指纹时普通审计保留空值，带源稿的 `--require-word` 要求重建。指纹只证明配置一致，实际样式和页面仍须核对证据。
- 补齐所有 `FIGURE_PLACEHOLDER`。带源稿的 `--require-word` 会将其升级为错误。逐项确认 `LITERAL_CITATION`，需要动态引用时改用文献标识。

正式交付须同时确认命令退出码为 0、JSON 顶层 `status` 为 `ok`、刷新结果 `word_refresh.status` 为 `passed`、审计结果 `evidence.structure_status` 与 `evidence.word_layout.status` 均为 `passed`。若结构失败而 Word 排版通过，按诊断中的源稿路径、行号和章内位置检查首处差异，修正后重新执行整个交付流程。

内容比对会忽略普通文字中的空白差异，代码保留缩进和换行。Word 压缩或重新编码图片可能导致文件摘要改变。使用源稿重建并确认图片变化原因。排版检查只覆盖项目启用的规则。要求完整 OOXML 规范校验时，另行记录 SDK 版本、目标版本和结果。

### 文件属性和重排

构建稿的核心属性只写入源稿标题（如有）和版式指纹。构建时省略模板作者、旧时间、预览缩略图和未实测的页数等统计。Word 刷新保存后可能写入当前用户、修改时间、应用名和统计值。交付前如有匿名要求，请核对最终副本的文件属性，不要删除用于正式验收的 `identifier`。

新稿采用 Word 兼容模式 15。旧稿用模式 14 时，重建后个别混排段落的换行可能改变。请重新运行排版验收，核对临界行数、跨页表格、标题分页和目录页码。指定字体须在验收机器上可用。

### 输入与资源

只处理可信的本地工程和文档。清单、版式与图片支持绝对路径和 `../`，执行前核对工程外资源。归档时优先改用工程内相对路径，检查本地文件链接在交付环境中是否仍可打开。工具不会全面检查外部链接可达性，也没有为大型 DOCX 解压或超长表格设置统一资源上限。

### 验收边界

`audit --source` 按章节书签核对内容、顺序和标题样式层级，并检查章外的顶层段落与表格。自动生成的标题、封面与目录占用独立范围。空段、单独分页符和分节符允许存在。正文包含内容时必须保留正文起点书签。

交付前另行核对封面栏目、列表缩进与编号、超链接目标、图片尺寸和替代文字、目录开关、字体与段落细节。结构检查无法覆盖任意 Word 内容控件、修订记录或浮动对象。只对启用并实际运行的 Word 规则报告通过。

源稿对照拒绝正文树中的 `w:altChunk`，核对参考文献标题角色、段落及其样式中直接声明的大纲级别、封面标题顺序和目录标题。目录域只接受空白分隔、生成的更新提示和目录样式条目。样式继承链、目录缓存逐字真实性、封面字段内容和校标身份仍需人工复核。页眉页脚文字、脚注、尾注、批注不参与源稿文字比对。公式核对将 Word 保存时可能转换的 `ℓ` 和 `l` 视为等价，区分二者的稿件须人工检查。

无论是否提供 `--source`，`audit` 都检查各节显式引用的页眉、页脚关系。可读取的文档若存在断链或关系类型错误，会返回 `DOCX_RELATIONSHIP_INVALID`，退出码为 2，保留结构证据。省略引用时允许继承前节同类型页眉或页脚。

参数解析成功后，`--format json` 的结果为单个 JSON 对象。无法打开或解压的 DOCX 返回 `DOCX_READ_FAILED`，此时 `evidence` 为 null。命令执行期间的意外内部异常返回 `INTERNAL_ERROR`。两者均退出 1，停止交付。前者请检查文件或重新构建，后者请保留命令、版本和诊断供排查。

严格模式跳过 Word 会返回 `DOCX_WORD_REQUIRED`。结构状态只描述 DOCX 本身，占位图等交付要求仍可导致顶层失败。刷新参数解析通过后，路径校验、Word 跳过或刷新异常均返回 1。旧版刷新 JSON v1 的顶层状态为 `passed`、`skipped` 或 `error`。若清理失败，请先核对返回的输出路径，文件可能已经发布。

## 常见诊断

下表仅列出常见错误码。

| 代码 | 修复动作 |
| --- | --- |
| `PROFILE_INVALID` | 根据诊断检查 TOML 类型、范围和字段名 |
| `DOCX_PROFILE_MISMATCH` | 恢复构建版式，修改过配置则重新生成 |
| `DOCX_SOURCE_CONTENT_OUTSIDE_CHAPTER` | 检查提示的文档块，需保留的增补内容写回源稿 |
| `DOCX_SOURCE_CHAPTER_CONTENT` | 核对章内块顺序、标题级别和目录收录属性 |
| `DOCX_BODY_START_MISSING`、`DOCX_PROFILE_MISSING` | 从原始清单和版式重新构建、刷新 |
| `DOCX_SOURCE_TITLE` | 核对文首标题、副标题和顺序，旧稿重建 |
| `REFERENCE_NOT_FOUND`、`DUPLICATE_ID` | 核对清单和全文标识，修正引用 |
| `NUMBER_REQUIRED` | 为引用目标启用编号或删除无用标识 |
| `TABLE_EXTRA_CELLS` | 对齐列数，转义单元格中的竖线 |
| `MATH_INVALID` | 检查对应公式的语法与支持范围 |
| `OUTPUT_EXISTS` | 换输出路径，确认可覆盖后才用 `--force` |

## 复用已交付报告

先区分生成稿、Word 刷新稿、最终提交稿和 PDF。按清单读取实际引用的章节与图片，检查旧脚本是否改写编号、目录、题注或封面。用提交稿确认最终采用的样式，用源稿审计定位手改内容。封面替换、正文润色和插图调整分别记录，未经确认不要覆盖历史稿件。记录每章起页与最终 PDF 页数，DOCX 属性中的页数可能过期。若实测页数违反项目阈值，报告差异并确认任务要求。

复用结构时，设计类报告可从任务与评测口径、相关工作及选型、方法实现、实验分析、结论组织正文。多实验报告可逐章写简介、原理、内容、总结。先核对本次数据与实验过程，再填写结果。保留源稿与成品之间的图表标识映射，跨项目复用示例前去除个人信息和旧结论。

## 实验型报告的复建说明

为关键图表记录输入数据或指标文件、生成命令、样本范围、划分、实际样本数、统计口径和所用权重。能取得时记录权重版本或校验值，并说明掩码、推理参数和指标聚合方式。正文给出归档分数的来源，单独注明独立复算使用的输入、输出和结果。缺少真值或完整量化评价的样例以定性观察表述，注明选择范围和典型失败情形。

可采用「归档记录中的得分为……」「在相同划分及权重下复算得到……」「无真值的样图中观察到……」等表述，并在相应句子旁注明记录或样例范围。
