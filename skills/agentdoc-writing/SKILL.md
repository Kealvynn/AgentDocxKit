---
name: agentdoc-writing
description: Draft and check single or multi-chapter Markdown reports, apply assignment-specific TOML layouts, and generate editable Word documents with cross-references using AgentDocKit.
---

# 从 Markdown 生成 Word

1. 从任务规范提取硬性要求、可用的默认值与未确定项。按 [版式参考](references/layouts.md) 对应到内容角色和 TOML 字段。遗漏会影响交稿时，集中说明冲突或未覆盖的要求。
2. 按 [源稿语法](references/source-format.md) 编排用户的 Markdown。图、表、公式、代码清单和文献用稳定标识引用。[完整示例](assets/example/report.md) 展示可用写法。
3. 写稿或调版式时可用 `check --format json --show-profile`。交付时运行 `build`，再用 `audit --source INPUT` 核对引用和实际版式。构建时指定 `--profile` 的话，验收时传入同一份。按 [构建与交付流程](references/workflow.md) 汇报验收结果。如能使用桌面 Word，更新域并抽查显示和分页。保留重建所需源稿、版式和资源。

本 Skill 需要 `docxkit` 0.4.0 或更新版本。用 `docxkit --version` 检查版本。已安装依赖的 AgentDocKit 仓库可使用 `uv run --locked docxkit` 执行同一套命令。
