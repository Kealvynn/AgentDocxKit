# 故障定位与复建

先看失败命令的退出码、`diagnostics`、`word_refresh.reason` 或 `evidence.word_layout.issues`。按文件和行号修正最早的源稿错误。重建后再执行[验收流程](workflow.md)。

## 常见诊断

按代码查找。分组仅便于定位，严重程度以本次命令结果为准。

### 输入与版式

| 代码 | 含义与修复动作 |
| --- | --- |
| `DOCX_BODY_PAGE_SETUP` | 按版式检查每个正文节的纸张宽高、方向和四边页边距，允许 1 twip 取整差。 |
| `DOCX_SOURCE_NUMBERING` | 核对标题、列表的自动编号、层级、起始值、续段及独立列表的重启设置。按源稿重建并刷新。 |
| `TOC_EMPTY` | 目录开启但合稿后没有条目。核对标题级别、前置标题和正文标题的 toc、参考文献的 toc_level，或关闭目录 |
| `DOCX_FIELD_SEMANTICS` | 核对受管域是否锁定、SEQ 是否重置、REF 是否保留跳转和文献编号开关、目录范围是否改变。按源稿重建并刷新 |
| `DOCX_TOC_ENTRY` | 检查目录缓存的条目数、层级、标题和行内公式。刷新整个目录后重新验收 |
| `INPUT_TYPE`、`INPUT_READ_FAILED`、`INPUT_ENCODING` | 核对输入类型、文件可读性及 UTF-8 编码 |
| `INPUT_PREPARATION_FAILED` | 按错误详情检查路径、文件和准备环境 |
| `PROJECT_TOML_INVALID`、`PROJECT_INVALID` | 分别检查清单 TOML 语法和项目字段约束 |
| `PROJECT_METADATA_LOCATION` | 标题与副标题只放在首份源稿 |
| `PROFILE_TYPE`、`PROFILE_READ_FAILED`、`PROFILE_ENCODING` | 检查版式文件类型、访问权限与 UTF-8 编码 |
| `PROFILE_TOML_INVALID`、`PROFILE_INVALID` | 分别核对版式 TOML 语法和字段类型、范围 |

### 源稿与资源

| 代码 | 含义与修复动作 |
| --- | --- |
| `MARKDOWN_DEPTH`、`MARKDOWN_INVALID` | 降低嵌套深度，修正不支持的 Markdown |
| `DOCUMENT_INVALID`、`TITLE_TOO_LONG` | 按提示修正全文约束，文档属性标题最多 255 字符 |
| `CAPTION_MULTILINE` | 题注写为单行 |
| `DUPLICATE_ID`、`REFERENCE_NOT_FOUND`、`NUMBER_REQUIRED` | 确保标识唯一、目标存在且启用编号 |
| `LINK_INVALID`、`HEADING_NOT_FOUND` | 修正链接路径或章节标题锚点 |
| `TABLE_TOO_WIDE` | Word 表格每行最多 63 个单元格，按列拆表并保留标识列 |
| `TABLE_EXTRA_CELLS`、`TABLE_WIDTH_TOO_SMALL` | 检查列数，转义竖线，列宽换算后至少 1 twip |
| `MATH_INVALID` | 检查公式命令和括号配对，独立等式拆成多个公式块 |
| `IMAGE_READ_FAILED`、`IMAGE_INVALID`、`IMAGE_SIZE_INVALID` | 检查本地路径、图片解码和尺寸 |
| `IMAGE_UNVERIFIED` | 将无法验证的 EMF 或 WMF 转为 PNG |
| `LITERAL_CITATION`、`FIGURE_PLACEHOLDER` | 复核手写文献编号和缺图占位，交付前补齐 |

### 输出与运行

| 代码 | 含义与修复动作 |
| --- | --- |
| `COVER_DOCX_READ_FAILED`、`COVER_DOCX_EMPTY` | 检查路径和扩展名，在 Word 中另存含有效内容的 DOCX |
| `COVER_DOCX_SECTION`、`COVER_DOCX_PAGE_BREAK` | 只保留一节，删除分页符并关闭段前分页 |
| `COVER_DOCX_FIELD`、`COVER_DOCX_UNSUPPORTED`、`COVER_DOCX_RELATIONSHIP` | 将域转换为静态文字，移除链接，重新插入内嵌图片或修复页眉页脚关系。导入失败时检查样式和编号依赖、书签配对，改用普通项目符号 |
| `DOCX_COVER_MISSING` | 核对首节分节符、正文起点和前置章节范围，按清单重建 |
| `DOCX_COVER_CONTENT_MISMATCH` | 核对自动封面字段和校标。外部封面需核对首节页面设置，按部件和块位置检查封面文字、表格、图片及页眉页脚，确认源文件后重建 |
| `DOCX_COVER_INHERITANCE` | 核对后续节是否链接了封面的页眉或页脚，断开继承并恢复正文页码 |
| `OUTPUT_TYPE`、`OUTPUT_INPUT_CONFLICT` | 确认输出为独立 DOCX，避免覆盖清单、源稿、版式、封面、校标或图片 |
| `OUTPUT_EXISTS` | 换输出路径，确认可覆盖后才用 --force |
| `OUTPUT_PERMISSION`、`OUTPUT_FAILED` | 检查权限、文件占用和发布错误详情 |
| `INTERNAL_ERROR` | 保留最小复现、版本和命令，停止交付 |

### 成品结构

| 代码 | 含义与修复动作 |
| --- | --- |
| `DOCX_READ_FAILED` | 检查文档是否损坏，无法读取时 evidence 为空 |
| `DOCX_ATTRIBUTE_INVALID`、`DOCX_RELATIONSHIP_INVALID` | 按部件路径、样式 ID 和属性名检查数值、枚举或包内关系。损坏属性只在审计内存副本中隔离，原件不变，交付前按源稿重建。 |
| `DOCX_IMAGE_INVALID`、`DOCX_IMAGE_MISSING`、`DOCX_IMAGE_SIZE_INVALID` | 核对嵌入图片的解码、关系标识和宽高 |
| `DOCX_IMAGE_UNVERIFIED` | 将无法验证的矢量图转换后重建 |
| `DOCX_LINK_MISSING`、`DOCX_LINK_UNRESOLVED` | 检查超链接目标及其关系或内部锚点 |
| `DOCX_BOOKMARK_DUPLICATE`、`DOCX_BOOKMARK_INVALID` | 检查书签名称唯一性及起止标记 |
| `DOCX_FIELD_INVALID`、`DOCX_FIELD_UNEXPECTED`、`DOCX_REF_UNRESOLVED` | 检查域结构、指令类型及 REF 目标 |
| `DOCX_TABLE_STRUCTURE`、`DOCX_TABLE_SPLIT_VALUE` | 核对表格结构、每行实际单元格数（最多 63 个）和行跨页属性值 |
| `DOCX_FRONT_SECTION`、`DOCX_BODY_START_MISSING`、`DOCX_BODY_PAGINATION` | 核对前置节、正文起点和页码起算设置 |
| `DOCX_TOC_MISSING`、`DOCX_PROFILE_MISSING`、`DOCX_PROFILE_MISMATCH` | 核对目录域和版式指纹，用正确版式重建 |

### 源稿比对

| 代码 | 含义与修复动作 |
| --- | --- |
| `DOCX_SOURCE_TITLE`、`DOCX_SOURCE_OUTLINE`、`DOCX_SOURCE_HEADING_TARGET` | 对照文首标题、段落大纲级别和标题书签 |
| `DOCX_SOURCE_CHAPTER_EMPTY`、`DOCX_SOURCE_CHAPTER_MISSING` | 检查空章或缺章，恢复章节边界 |
| `DOCX_SOURCE_CHAPTER_ORDER`、`DOCX_SOURCE_CHAPTER_REGION` | 核对清单顺序、前置页和正文范围 |
| `DOCX_SOURCE_CHAPTER_CONTENT`、`DOCX_SOURCE_CONTENT_OUTSIDE_CHAPTER` | 核对章内块顺序和章外增补，将有效修改写回源稿 |
| `DOCX_SOURCE_UNSUPPORTED_CONTENT` | 对照诊断中的节点，检查外部导入、包裹正文的内容控件、特殊符号或嵌入对象。将需要保留的内容写回源稿后重建 |
| `DOCX_SOURCE_LINK_TARGET`、`DOCX_SOURCE_BOOKMARK_MISSING` | 检查链接目标与缺失书签 |
| `DOCX_SOURCE_REF_EXTRA`、`DOCX_SOURCE_REF_MISSING`、`DOCX_SOURCE_REF_ORDER` | 逐项比对正文 REF 数量和顺序 |
| `DOCX_REFERENCE_NUMBERING` | 核对文献段落的自动编号、列表起始值、书签与正文 REF 的段落编号开关。旧稿从 Markdown 重建 |
| `DOCX_SOURCE_SEQUENCE_COUNT`、`DOCX_SOURCE_SEQUENCE_TARGET` | 核对 SEQ 域类型、数量及目标书签范围 |

### 桌面排版

| 代码 | 含义与修复动作 |
| --- | --- |
| `DOCX_WORD_REQUIRED` | 查看 Word 跳过原因，恢复桌面环境后重新严格验收 |
| `WORD_COVER_PAGES` | 对照 sections 和 word_layout.section_start_pages 的节数，再确认前两节从物理第 1、2 页开始。检查封面溢出、空白页和分节方式 |
| `WORD_TOTAL_PAGES`、`WORD_BLANK_PAGE`、`WORD_SPARSE_PAGE` | 核对总页数、正文空白页和稀疏页提示 |
| `WORD_SECTION_MISSING`、`WORD_SECTION_PAGES`、`WORD_PARAGRAPH_LINES` | 核对指定标题、区段页数和叙述段落行数 |
| `WORD_HEADING_COUNT`、`WORD_HEADING_NUMBER`、`WORD_HEADING_NOT_PAGE_START` | 对照标题数量、自动编号及另页要求 |
| `WORD_TABLE_COUNT`、`WORD_TABLE_SPLIT` | 核对表格数量与跨页情况 |
| `WORD_CAPTION_SOURCE_MISSING`、`WORD_CAPTION_SPLIT` | 检查源稿定位标记及图表与题注是否同页 |
| `WORD_PAGE_FIELD_MISSING`、`WORD_TOC_NOT_UPDATED` | 检查页码域，重新刷新整个目录 |
| `WORD_TOC_COUNT`、`WORD_TOC_ENTRY` | 对照源稿预期条目数、Word 实测收录标题数、实际目录条目数，再核对标题编号和打印页码 |

## 复用已交付报告

先区分生成稿、Word 刷新稿、最终提交稿和 PDF。按清单读取实际引用的章节与图片，检查旧脚本是否改写编号、目录、题注或封面。用提交稿确认最终采用的样式，用源稿审计定位手改内容。封面替换、正文润色和插图调整分别记录，未经确认不要覆盖历史稿件。记录每章起页与最终 PDF 页数，DOCX 属性中的页数可能过期。若实测页数违反项目阈值，报告差异并确认任务要求。

### 分页复核

1. 固定源稿、工具版本、字体、Word 版本及打印设置。保留原始清单和成品，另建副本。用 `check --show-profile --format json` 核对生效版式，再刷新副本并运行严格审计。
2. 对比 `evidence.word_layout` 中的 `pages`、`body_start_page`、`headings` 和 `toc_entries`。先看正文起点，再找首个起页变化的章节。若章节均另页，检查前一章末尾。最后一章还要比较总页数。不要把目录显示页与物理页混用。
3. 检查分节、分页符、段距、图高、表格跨页及题注。对照 `[body]` 的 `keep_together`。启用后，正文和继承该设置的段落可能整段移到下一页。每次只在临时版式中改一个因素，重建、刷新并记录起页变化。总页数恢复相同仍需核对内容和版面。
4. 分开记录源稿匹配、Word 检查、历史差异与未核实事项。若出现 `WORD_TOTAL_PAGES`，报告实测页数和项目上下限。保留要求，优先修订源稿或版式。只有任务要求确实改变时才更新约束。

`audit` 在 `evidence.styles` 中列出样式显式设置的 `keep_together`（段中不分页）、`keep_with_next`（与下段同页）和 `page_break_before`（段前分页）。缺省表示样式未直接声明，可能继承。段落直接格式和最终分页仍以实际文档为准。

## Word 超时或未启动

`refresh` 和 `audit --word` 或 `audit --require-word` 共用 `--word-timeout SECONDS`。默认等待 90 秒，接受大于 0 且不超过 86400 的秒数，可按长文档实际刷新耗时调整。超时后最多额外预留 5 秒关闭文档和 Word。若 COM 调用卡死，可能仍有残留实例。先检查弹窗和诊断中的暂存目录，避免直接结束所有 Word 进程。

### Windows 受限工作区

低完整性进程也可能无法向普通用户目录 `build`。出现 `OUTPUT_PERMISSION` 时检查输出目录写权限和目标文件占用，选择可写目录或在正常用户环境重新构建。

`refresh` 和实排审计在启动 Word 之前检查进程完整性。遇到 `Low integrity process` 时，本次操作为 `skipped`，没有启动 Word。先在普通用户终端检查 `Get-Command agentdocxkit` 的路径。即使终端本身正常，受限目录内的 `.venv` 启动器也可能让子进程以低完整性运行。可用 `icacls .` 和 `icacls .\.venv\Scripts\python.exe` 检查是否标有 Low Mandatory Level。

在授权的桌面用户环境中使用工作区外正常安装的 CLI。只对可信的本地源稿构建，直接把构建稿和刷新副本输出到用户指定的普通文档目录。源稿和资源可留在项目内。重新执行完整流程，核对严格审计状态。无可用环境时报告未实排，不自动提权或更改目录权限。

若 Word 提示“来自 Internet”，可在 Windows PowerShell 对原件和副本分别运行 `Get-Item -LiteralPath .\draft.docx -Stream *`。存在 `Zone.Identifier` 时，用 `Get-Content -LiteralPath .\draft.docx -Stream Zone.Identifier` 核对来源区域。主文件哈希相同也可能有不同的来源标记。单独记录受保护视图与工作文件错误，勿自动解除阻止、修改信任位置或关闭安全保护。

## 文件属性和资源

构建稿的核心属性只写入源稿标题（如有）和版式指纹。构建时省略模板作者、旧时间、预览缩略图和未实测的页数等统计。Word 刷新保存后可能写入当前用户、修改时间、应用名和统计值。交付前如有匿名要求，请核对最终副本的文件属性，`audit --source` 要求保留构建时写入的 `identifier`。缺失或前缀不匹配时须从源稿重建。

新稿采用 Word 兼容模式 15。旧稿用模式 14 时，重建后个别混排段落的换行可能改变。请重新运行排版验收，核对临界行数、跨页表格、标题分页和目录页码。指定字体须在验收机器上可用。

只处理可信的本地工程和文档。清单、版式与图片支持绝对路径和 `../`，执行前核对工程外资源。归档时优先改用工程内相对路径，检查本地文件链接在交付环境中是否仍可打开。工具不会全面检查外部链接可达性，也没有为大型 DOCX 解压或超长表格设置统一资源上限。

## 审计范围

`audit --source` 按章节书签核对内容、顺序和标题样式层级，并检查章外的顶层段落与表格。自动生成的标题、封面与目录占用独立范围。空段、单独分页符和分节符允许存在。正文包含内容时必须保留正文起点书签。

源稿对照拒绝正文树中的 `w:altChunk`，核对参考文献标题角色、段落及其样式中直接声明的大纲级别、封面标题顺序和目录标题。构建稿允许目录更新提示。刷新后按域结果边界、条目顺序和级别核对标题及公式。Word 可能将目录公式展平为普通数学字符，目录中的副本不计入正文公式总数。正文仍核对公式结构。自动封面会比对字段标签、预填值及校标内容，图像重新编码后各帧像素相同也可通过。样式继承链、目录缓存逐字真实性、自动封面留空项的手填内容仍需人工复核。外部封面按[清单](project.md#外部-docx-封面)对照静态内容与页眉页脚，修改源封面后必须重新构建。其余节的页眉页脚文字、脚注、尾注、批注不参与源稿文字比对。公式核对将 Word 保存时可能转换的 `ℓ` 和 `l` 视为等价，区分二者的稿件须人工检查。

源稿对照还会检查以下内容。遇到差异时先对照原始构建稿和 Word 刷新副本，定位是哪一步改变了目标。

- `DOCX_SOURCE_SEQUENCE_TARGET` 或 `DOCX_SOURCE_HEADING_TARGET` 表示书签与编号或标题位置不符。保留原稿，按源稿重建后复查引用与跳转。
- `DOCX_LINK_MISSING` 表示成品链接没有目标。`DOCX_SOURCE_LINK_TARGET` 表示链接目标或顺序与源稿不同。Word 可能将内部链接保存为 HYPERLINK 域，或将外部网址与片段分开保存。
- `DOCX_FIELD_UNEXPECTED` 表示正文出现非预期域。不要刷新来源不明的域。目录开启时须保留前置章节之后、正文之前的原生 TOC，页眉页脚中的 TOC 无法替代。目录内允许嵌套页码引用。
- 公式比对保留参数层级、运算符、重音和定界符，允许 Word 拆分文本与省略默认属性。仍需核对公式本身是否正确。
- `DOCX_BODY_PAGINATION` 提示核对起始页码、首页不同、奇偶页不同以及各节页脚继承。要求正文页码时，Word 实排按节检查实际用到的页脚类型是否有 PAGE 域，缺失时报 `WORD_PAGE_FIELD_MISSING`。域存在仍须抽查数字是否被隐藏或遮挡。

无论是否提供 `--source`，`audit` 都检查各节显式引用的页眉、页脚关系。可读取的文档若存在断链或关系类型错误，会返回 `DOCX_RELATIONSHIP_INVALID`，退出码为 2，保留结构证据。省略引用时允许继承前节同类型页眉或页脚。

正文比对保留词间空白，代码保留缩进和换行。Word 压缩或重新编码图片可能导致文件摘要改变。使用源稿重建并确认图片变化原因。排版检查只覆盖项目启用的规则。要求完整 OOXML 规范校验时，另行记录 SDK 版本、目标版本和结果。
