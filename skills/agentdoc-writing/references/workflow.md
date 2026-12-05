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

对单篇稿件直接传入 Markdown。对已有分章稿，按正文顺序把章节写入项目清单。

```toml
schema_version = 1
sources = ["章节/00-摘要.md", "章节/01-正文.md", "章节/02-参考文献.md"]
profile = "版式.toml"
```

命令行输入路径以当前工作目录为基准。清单中的 `sources` 和 `profile` 路径以清单所在目录为基准。每一章的图片和相对链接从该章所在目录解析。文档标题和副标题放在第一份源稿，参考文献放在全文最后。图、表、公式和文献标识在整篇文档范围内有效。

`profile` 可省略。命令行的 `--profile` 优先于清单中的版式，随后使用内置基础版式。`-o` 指定实际输出位置。

```powershell
docxkit check 报告.toml --format json --show-profile
docxkit build 报告.toml -o 报告.docx --format json
docxkit audit 报告.docx --source 报告.toml --format json
```

## 诊断和交付

命令参数通过解析后，`--format json` 在标准输出写一个对象。`schema_version` 为诊断协议版本，`tool_version` 为安装的 CLI 版本。`status` 取 `ok` 或 `error`。

- `check` 和 `build` 的 `profile.path` 表示所选文件，空值表示使用随包版式。`profile.fingerprint` 标识有效版式。加 `--show-profile` 后，`profile.effective` 展开配置值，以便核对任务要求。未能加载版式时可能没有有效值。
- `check` 和 `build` 的 `diagnostics` 带有文件、行号、错误码和严重级别。按错误码修复输入。检查 `FIGURE_PLACEHOLDER` 和 `LITERAL_CITATION` 警告，判断是否需要补图或把手写数字引用替换为文献标识。草稿可在存在警告时构建。
- `audit` 的 `evidence` 给出各节页面与页边距、主要段落样式中直接声明的属性、对象计数、各类域及序列数量，并检查正文和页眉页脚中的域、书签与内部书签链接。尺寸以厘米或磅表示，行距按对应规则取倍数或磅值。它可在安装 CLI 的环境中运行。
- `audit --source` 接受 Markdown 或项目清单。`evidence.source_comparison` 给出源稿与实际正文的引用和书签数量。比对按目标书签查找缺失或多出的引用，数量一致时还核对引用顺序。同一目标出现多次时，诊断会列出源稿中可能受影响的位置。
- 返回码 `0` 表示通过，`2` 表示输入或结构有错误，`1` 表示文件读写或渲染失败。使用 `--force` 可替换已有成品。

正式稿可用桌面 Word 更新正文域（`Ctrl+A`、`F9`），逐类抽查引用文字、跳转目标、题注位置和分页，使用页码时检查页脚。汇报已通过的源稿校验、成品结构检查和实际 Word 检查，并标出尚待核验的要求。保留 Markdown、TOML、分章清单和资源路径。
