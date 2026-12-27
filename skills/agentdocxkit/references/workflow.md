# 构建与验收

## 选择输入

在用户项目目录执行。分章清单直接用 `report.toml`，它已指定的版式无需再传。单篇稿用 `report.md`，指定外部版式时三个读取源稿的命令必须沿用同一份配置。每轮用新的输出名，避免把上轮产物误当作本轮结果。

~~~powershell
$source = 'report.toml'
$layout = @()
# 单篇自定义版式时改用下面两行
# $source = 'report.md'
# $layout = @('--profile', 'layout.toml')

agentdocxkit check $source @layout --show-profile --format json
if ($LASTEXITCODE) { throw '先修正源稿或版式' }
agentdocxkit build $source @layout -o draft.docx --format json
if ($LASTEXITCODE) { throw '构建失败' }
~~~

写稿阶段可单独运行 `check`。用 `profile.effective` 核对要求。某章缺失时先处理各章独立错误，补齐清单后再检查跨章引用。无法覆盖文件时换输出名，确定是可再生的旧副本才加 `--force`。

## 用桌面 Word 完成交付

沿用上面的变量。刷新生成新副本，审计只读该副本。两步各自检查返回码。

~~~powershell
agentdocxkit refresh draft.docx -o review.docx --format json
if ($LASTEXITCODE) { throw '刷新未完成，勿使用旧的 review.docx' }
agentdocxkit audit review.docx --source $source @layout --require-word --format json
if ($LASTEXITCODE) { throw '严格验收未通过' }
~~~

手工刷新时先复制文档，在 Word 中用 Ctrl+A、F9 更新正文域，右键目录选择「更新整个目录」，保存并关闭，随后审计实际保存的副本。如实注明手工操作。每次修订后从源稿重建。

## Word 不可用

~~~powershell
agentdocxkit audit draft.docx --source $source @layout --format json
if ($LASTEXITCODE) { throw '结构验收未通过' }
~~~

结构通过、实际分页通过和可交付是三个独立结论。即使结构通过，缺图或超页也会阻止正式验收。只汇报已测结构，目录、引用刷新和分页列为待验。`--word` 允许跳过，`--require-word` 将跳过判为失败。受限环境、超时和受保护视图见[故障定位](troubleshooting.md)。

## 怎样判读 JSON

| 步骤 | 交付前核对 |
| --- | --- |
| 每条命令 | 返回 0，顶层 `status = "ok"`，版本和输出路径正确 |
| check / build | 逐条核对 `diagnostics`。补齐 `FIGURE_PLACEHOLDER`，检查 `LITERAL_CITATION` 是否应改成域 |
| refresh | JSON 协议 v2 的 `word_refresh.status = "passed"`。核对目录、SEQ 和 REF 数量 |
| audit | `evidence.structure_status = "passed"`，`source_comparison` 中匹配章数等于预期章数，`profile.fingerprint` 与 `profile.build_fingerprint` 相同 |
| Word 实排 | `evidence.word_layout.status = "passed"`。核对实际启用的规则、`issues`、页数、标题起页和目录页码 |

刷新成功时，`word_refresh.reference_fields` 只统计保存后主文档中目录以外的 REF。旧版会混入输入稿已有的 PAGEREF。`toc_page_references` 和 `other_page_references` 分别统计目录内、外的 PAGEREF。`reference_updates` 累计脚本显式更新 REF 和 PAGEREF 的次数，含首次更新和各轮分页，不含 Word 在更新目录时的内部操作。`pagination_passes` 为收敛检查轮数。重复刷新时域数量应稳定，更新次数可以不同。

审计表中的 `source_comparison` 与 `profile` 均位于 `evidence` 下。退出 1 通常表示读写、生成或 Word 执行异常，退出 2 表示输入、结构、排版不合格或严格实排被跳过。刷新跳过返回 1。即使结构通过，篇幅越界或占位图也会阻止交付。问题定位见[诊断表](troubleshooting.md#常见诊断)。

有源稿定位时，诊断给出 Markdown 路径和行号。`page` 是从文件第一页起计的物理页码，`display_page` 是从所在节的起始值取到的打印页码。配置了封面、摘要和目录时，正文打印第 1 页可能是物理第 4 页。

## 抽查与交付

- `audit` 的 `evidence` 给出各节页面与页边距、主要段落样式中直接声明的属性、对象计数、各类域及序列数量，并检查正文和页眉页脚中的域、书签、图片和链接关系，解码内嵌图片，并核对正文和页眉页脚的表格网格与行属性。未指定 `--source` 时，`evidence.source_checked` 为 false，只检查成品结构，不能据此确认源稿一致。外部链接只检查关系，目标网站的可访问性由作者确认。尺寸以厘米或磅表示，行距按对应规则取倍数或磅值。
- `audit --source` 对照成品的实际章节范围和块顺序、段落和嵌套列表文字、题注、表格单元格、代码原文、图片文件摘要、公式文字和主要运算结构、文献条目、引用目标与顺序、序列域类型与数量，以及带标识目标范围内的序列域。`evidence.source_comparison` 提供计数，章节缺失或换序会报告源文件。旧生成件可以单独做结构审计。若旧表格的 `cantSplit` 触发 `DOCX_TABLE_SPLIT_VALUE`，请用新版重建。用分章清单验收交付时请先从源稿重建，以便获得章节范围。
- 自动封面逐项核对标题、副标题、校标图像、字段顺序、标签和已填值。清单留空的值允许手填，单独核实其准确性。
- 清单使用外部 DOCX 封面时，`audit --source` 还会比较首节纸张尺寸、方向、页边距、装订线、页眉页脚距离、首页设置，以及文字、图片、表格及各类页眉页脚，并检查后续节是否仍引用封面部件。通过后，`source_comparison.cover_blocks_checked` 为封面内容块数，`objects` 不含封面。加上 `--require-word` 后，实排还会核对节数及前两节的起始物理页（1、2）。对照源封面与交付稿首页，另行复核换行、校标、表格和页眉页脚。

抽查封面、列表编号、字体、跳转目标、目录、图表尺寸、公式符号、打印页码与跨页情况。结构检查无法覆盖任意内容控件、修订记录和浮动对象。保留源稿、清单、版式、资源及工具版本。最终说明交付副本路径、执行了哪些检查、实测结果、未解决的问题。旧报告重建另见[分页复核](troubleshooting.md#分页复核)。

[实验示例](../assets/course-report/report.toml) 刷新后应有 5 个 SEQ、7 个 REF、3 个目录 PAGEREF 和 1 个目录。附录另页且不入目录，参考文献入目录且无章号。示例的复算结果为 0.1123。不要把这些数量或篇幅约束套到其他项目。

### 实排记录示例

交付时读取 `evidence.layout_checks`，它记录合并默认值后的规则。布尔值 false、页数或行数上限 0、空标题级别列表表示未启用相应限制。未传源稿时只使用默认规则。没有 `word_layout` 表示未请求，skipped 表示未运行，error 表示执行异常，failed 表示发现违规，passed 只覆盖已启用规则。计数为零时核对源稿是否有适用对象。

例如，结构通过，Word 通过，max_pages 为 8，实排 7 页，table_splits 为 false，跨页表格未检查。页码续排时 PAGE 域初始留空，刷新后以实际打印页码为准。EMF/WMF 未验证会阻止交付，请换用可解码的位图重建。

带源稿时按顺序对照段落、表格和题注中的文字、公式、引用位置，保留词间和代码空白。核对物理单元格跨度与合并状态、各正文节的纸张、方向及四边页边距（允许 1 twip 误差）。正文首节按配置起算，后续有内容的节应连续编号。页码最终显示和实际换页仍需 Word 实排。

结构审计解析段落或样式绑定的编号实例和级别，核对标题、列表、文献的编号模板、起始值、分组和重启。默认题注分类为“图”“表”“公式”“代码”。自定义英文题注文案不改变分类，旧的 Listing 序列需从源稿重建。

带源稿的 Word 实排会逐项对照正文标题是否应有编号。WORD_HEADING_NUMBER 表示编号有无与源稿不符，WORD_HEADING_COUNT 表示标题数量不符。仍需人工核对编号具体值、列表续排、最终样式、内容控件、修订、浮动对象、批注、脚尾注、封面及页眉页脚文字。版式指纹仅证明构建时记录的配置。
