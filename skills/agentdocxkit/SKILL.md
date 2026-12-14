---
name: agentdocxkit
description: 用 AgentDocxKit 将单篇或分章 Markdown 写成可编辑的 Word 报告，按 TOML 定制版式、自动编号、目录与交叉引用，检查课程报告、实验报告和技术文档。适用于 Markdown to DOCX、Word 排版与交付验收。需要 agentdocxkit 和 Python 3.12+，刷新域和实排需 Windows 桌面 Word。
---

# 从 Markdown 生成 Word

1. 从任务规范提取硬性要求、可用的默认值与未确定项。按 [版式参考](references/layouts.md) 对应到内容角色和 TOML 字段。遗漏会影响交稿时，集中说明冲突或未覆盖的要求。
2. 按 [源稿语法](references/source-format.md) 编排用户的 Markdown。图、表、公式、代码清单和文献用稳定标识引用。[完整示例](assets/single-report/report.md) 展示可用写法。
3. 使用外部版式时，`check`、`build` 和 `audit --source` 必须沿用相同的 `--profile 版式.toml`，也可统一使用清单中的 `profile`。写稿时用 `check` 定位问题。交付时依次运行 `build`、`refresh` 和 `audit --source INPUT --require-word`。正式交付前补齐占位图，逐条确认手写引用，核对源稿章节匹配数和版式指纹。验收时核对命令退出码、顶层状态、结构结果和 Word 实排结果。任一必需检查失败或跳过时，记录受影响的文件和原因。按 [构建与交付流程](references/workflow.md) 汇报结构与 Word 实测状态，并保留重建所需源稿、版式和资源。

默认使用中文报告版式。先核对任务规定的章号、分页和目录范围，再用 `check --format json --show-profile` 核对生效值。校标、个人信息与行数要求按项目提供。

需要封面、摘要、目录、正文页码或段落篇幅验收时，复制整个 [多章节示例目录](assets/course-report/)，保留 sampling.png。按[课程报告流程](references/workflow.md#课程报告的前置页和实际排版)运行，先核对实际生效的题注和缺图提示，再开始分章写作。

[技术报告](assets/layouts/technical-report.toml)、[建议书](assets/layouts/proposal.toml)和[英文备忘录](assets/layouts/memo.toml)可作为定制版式的起点。

安装需要 Python 3.12+。若命令缺失，在 AgentDocxKit 源码仓库根目录运行 `uv tool install .`，或使用 `uv tool install 路径.whl` 安装提供的包。单独复制 Skill 不会安装 CLI。刷新和实排需要 Windows、Windows PowerShell 和可用的桌面 Word。低完整性进程会跳过 Word，请参照 [受限工作区说明](references/workflow.md#windows-受限工作区)。缺少 Word 时只做结构验收并列出待验项。

本 Skill 需要 `agentdocxkit` 0.7.0 或更新版本。用 `agentdocxkit --version` 检查版本。已安装依赖的 AgentDocxKit 仓库可使用 `uv run --locked agentdocxkit` 执行同一套命令。
