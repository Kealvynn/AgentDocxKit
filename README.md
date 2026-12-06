# AgentDocKit

从 Markdown 生成可继续编辑的 DOCX。支持标题层级、列表、图表、Word 原生公式、代码清单、题注和可更新的交叉引用。

## 安装与运行

需要 Python 3.12 或更高版本。从项目目录运行 `uv tool install .` 可在其他目录使用 `docxkit`。也可以用 `uv build --wheel` 构建本地安装包。下方工作流适用于 0.5.1 或更新版本。

```powershell
docxkit check 源稿.md
docxkit build 源稿.md -o 成品.docx
docxkit check 源稿.md --profile 版式.toml
docxkit build 源稿.md --profile 版式.toml -o 成品.docx
docxkit check 报告.toml --format json --show-profile
docxkit build 报告.toml -o 成品.docx --format json
docxkit audit 成品.docx --source 报告.toml --format json
docxkit refresh 成品.docx -o 验收稿.docx
docxkit audit 验收稿.docx --source 报告.toml --require-word --format json
```

`check` 校验源稿及版式，`--show-profile` 可在 JSON 中展开最终配置。`build` 使用同一套校验，`--force` 可替换已有成品。`audit` 可读取 DOCX 的实际页面、样式和域，检查域与引用书签结构。

报告清单按顺序列出章节，适合已有分章稿件。图片和相对链接以引用它们的章节为基准。版式按命令行 `--profile`、清单版式、内置版式的顺序选取。 [构建与交付验收](skills/agentdoc-writing/references/workflow.md)

## 源稿与版式

Markdown 保存内容、结构和稳定引用标识。页面、字体、标题编号、图表称呼、题注位置、表格样式和分页由版式 TOML 控制。省略 `--profile` 时使用通用基础版式。项目 TOML 以 `schema_version = 1` 开头，只需填写要调整的字段。

基础版式采用 A4 常规页边距。正文为宋体小四，1.5 倍行距，首行缩进 2 字符，段前段后 0 行，两端对齐。标题按「一、」「（一）」「1」「1.1」「1.1.1」逐级自动编号，第六级继续细分。

- [Markdown 语法与引用](skills/agentdoc-writing/references/source-format.md)
- [版式字段与配置规则](skills/agentdoc-writing/references/layouts.md)
- [完整源稿示例](skills/agentdoc-writing/assets/example/report.md)
- [含封面、自动目录和正文页码的分章示例](skills/agentdoc-writing/assets/course-report/report.toml)
- [技术报告](examples/technical-report.toml)、[建议书](examples/proposal.toml)和[英文备忘录](examples/memo.toml)版式示例

用同一份 Markdown 切换版式时，源稿中的稳定标识保持原样。生成器会按所选版式更新题注、编号和正文引用。在桌面 Word 中用 `Ctrl+A`、`F9` 更新正文域。

## Codex 写作 Skill

安装 CLI 后，把 [agentdoc-writing](skills/agentdoc-writing) 目录复制到用户目录的 `.agents/skills/`。在 Codex 中可用 `$agentdoc-writing` 调用。

```powershell
$skillDirectory = Join-Path $env:USERPROFILE '.agents\skills'
New-Item -ItemType Directory -Path $skillDirectory -Force | Out-Null
Copy-Item -LiteralPath '.\skills\agentdoc-writing' -Destination $skillDirectory -Recurse -Force
```

开发环境使用 `uv sync --locked`，运行测试用 `uv run --locked python -m unittest discover -s tests`。

