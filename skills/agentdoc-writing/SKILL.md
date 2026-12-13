---
name: agentdoc-writing
description: Draft and check single or multi-chapter Markdown reports, apply assignment-specific TOML layouts, and generate editable Word documents with cross-references using AgentDocKit.
---

# 从 Markdown 生成 Word

1. 从任务规范提取硬性要求、可用的默认值与未确定项。按 [版式参考](references/layouts.md) 对应到内容角色和 TOML 字段。遗漏会影响交稿时，集中说明冲突或未覆盖的要求。
2. 按 [源稿语法](references/source-format.md) 编排用户的 Markdown。图、表、公式、代码清单和文献用稳定标识引用。[完整示例](assets/example/report.md) 展示可用写法。
3. 写稿时用 `check` 定位问题。交付时依次运行 `build`、`refresh` 和 `audit --source INPUT --require-word`。验收时核对命令退出码、顶层状态、结构结果和 Word 实排结果。任一必需检查失败或跳过时，记录受影响的文件和原因。按 [构建与交付流程](references/workflow.md) 汇报结构与 Word 实测状态，并保留重建所需源稿、版式和资源。

需要封面、摘要、目录、正文页码或段落篇幅验收时，从 [多章节示例](assets/course-report/report.toml) 开始。

本 Skill 需要 `docxkit` 0.5.3 或更新版本。用 `docxkit --version` 检查版本。已安装依赖的 AgentDocKit 仓库可使用 `uv run --locked docxkit` 执行同一套命令。
