---
name: agentdocxkit
description: 从单篇或分章 Markdown 生成可编辑的 Word DOCX。适用于按任务定制 TOML 版式、编排图表和公式、生成可更新的目录与交叉引用，以及复建、检查和交付报告。
---

# 从源稿到 Word

先确认交付物、格式要求和已有材料。用 `agentdocxkit --version` 核对 CLI。以下路径相对本 Skill，命令在用户项目中运行。

| 当前任务 | 从哪里开始 |
| --- | --- |
| 已有 Markdown | 直接检查原稿，按[源稿语法](references/source-format.md)修正不支持的写法。已有清单时沿用它 |
| 从零写报告 | 把 [starter](assets/starter/) 复制到新目录，替换正文的 `【待填` 标记，按[项目组织](references/project.md)增加章节、封面和检查项 |
| 按学校或任务要求调格式 | 读[版式速查](references/layouts.md)，只覆盖有要求的字段。用 `check --show-profile --format json` 核对生效值 |
| 需要图、表、公式、代码和文献引用 | 参照[单篇实例](assets/single-report/report.md)复制目标块与引用，替换数据、标识和出处 |
| 已有学校封面 | 先填写单页 DOCX，参照[外部封面清单](assets/course-report/external.toml)和[支持范围](references/project.md#外部-docx-封面)。修改源封面后重建、刷新、严格验收并对照首页 |
| 需要摘要、实验章号、附录或正文页码 | 对照[分章实例](assets/course-report/report.toml)和[实验版式](assets/course-report/layout.toml)。实例的篇幅限制仅用于该示例 |
| 原稿复建、页数漂移、Word 不可用 | 查[故障定位](references/troubleshooting.md)，区分手工修改、源稿变化和排版差异 |

## 最短工作流

1. 把内容和稳定标识写入 Markdown。把清单顺序和验收条件放入 `report.toml`，把外观放入 `layout.toml`。单篇可以直接传入 Markdown。
2. 写作时运行 `agentdocxkit check report.toml`。从分章清单检查全稿，避免把跨章引用误判成缺失。
3. 按[构建与验收](references/workflow.md)执行 build → refresh → audit --source … --require-word。修订源稿后重建新副本。交付时列出文件、结构结果、Word 实测和未完成项。Word 未运行时明确标记，不能据此确认分页。

要求 Python 3.12+ 和 AgentDocxKit 0.10.0.dev0+。若只有 Skill，需从已取得的源码根目录运行 `uv tool install .` 或安装本地 wheel。刷新和实排需要 Windows 桌面 Word。
