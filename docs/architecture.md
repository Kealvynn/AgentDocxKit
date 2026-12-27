# AgentDocxKit 架构与迁移

本页对应 0.11.0。独立的 manage.py 管理 Windows 上的 CLI 与 Skill 生命周期。安装仍使用一个 Python 包，命令行仍提供 `check`、`build`、`refresh` 和 `audit`。仅使用命令行的项目可以继续使用原来的 Markdown、清单、版式文件和 JSON 解析方式。

## 从源稿到成品

```text
源稿和配置 → source → 解析结果 → preparation → 可生成的文档
                                  │              ├─ rendering → 原子写入 DOCX
                                  │              └─ 作为审计预期
                                  └─ 错误 → 源稿位置和修复提示
DOCX → inspection → 成品结构、书签和域 ─┐
DOCX → word → 真实分页和目录页码 ────────┼─ audit → 分项结论和退出状态
源稿预期（指定 --source 时）─────────────┘
DOCX → word → 暂存副本 → 更新域并保存 → 校验响应 → 发布刷新副本
```

[准备入口](../src/agentdocxkit/preparation/document.py)是检查、生成和带源稿审计共用的业务步骤。它读取清单，按命令行、项目清单、内置默认值的优先级选择版式。各章节独立保留源路径。缺章时继续报告已读章节的局部错误，等全文齐备再判定全局引用。

[语义分析](../src/agentdocxkit/preparation/validation.py)只收集资源请求。图片、公式和外部封面由[资源准备](../src/agentdocxkit/preparation/resources.py)按文档处理。分析完成后以只读映射和元组交接引用关系。图片与公式索引也只读，底层 XML 对象仍须复制后再改写。

只有全部必需资源和版式指纹已就绪、没有错误时才构造 [ReadyDocument](../src/agentdocxkit/preparation/__init__.py)。生成器和审计器依赖这份数据定义，无需导入准备流程或源稿解析器。诊断可能包含警告。缺图占位允许生成草稿，但会阻止严格交付。写入前核对清单、章节、版式、图片、校标和外部封面的实际路径，使用同目录临时文件和原子替换保护原稿。

## 规则在哪里修改

| 需求 | 主要修改位置 | 如何验证 |
| --- | --- | --- |
| 新版式字段 | `domain/layout.py` 定义类型及约束，`source/profiles.py` 解析，`layouts/default.toml` 设置默认值 | 核对配置参考、边界值、默认及覆盖场景 |
| 新编号对象 | `domain/model.py`、`domain/numbered.py`、`domain/semantics.py` | 源标识、显示编号、域和真实 Word 选择列表各有预期 |
| 修改样式或写入 | `rendering/` 调用 `ooxml/` 的样式、图像与 XML 操作 | 对照正常成品，再对成品做独立篡改 |
| 结构、引用比对 | `inspection/document.py` 汇集字段、章节、封面和分节证据 | 只改 DOCX 中的 REF，核对诊断指向源稿 |
| 新增分页要求 | `domain/project.py` 描述约束，`word/` 采集证据，`inspection/pagination.py` 作判断 | 构造边界数据并运行桌面 Word 实测 |
| 修改命令或输出 | `cli.py`、`results.py`、`presentation.py` 和 Skill | 对照文本、JSON、状态码与隔离安装后的行为 |

编排保留在 `pipeline.py` 和 `audit.py`。两个入口共享准备步骤和 OOXML 约定。读取器独立读取实际文件，生成器与读取器互不导入。公共规则可复用，一项规则的验证还应有独立预期或手工改坏的成品。[架构测试](../tests/test_architecture.py)在单元测试中检查静态循环依赖、领域层外部依赖和生成、审计、准备之间的依赖方向。

## Python 脚本迁移

以下路径以 `agentdocxkit.` 为前缀。Python 内部路径随架构变更。需要稳定集成的外部项目优先使用安装后的 CLI 和 JSON。

| 原导入或资源 | 新位置 |
| --- | --- |
| `pipeline.run`、`audit.audit_document` | 保持原入口 |
| `pipeline.prepare`、`validate.ReadyDocument` | `preparation.document.prepare`、`preparation.ReadyDocument` |
| `validate.validate` | 需要完整文档用 `prepare`，仅分析已解析源稿用 `preparation.validation.analyze` |
| `model`、`numbered`、`validate.Target` | `domain.model`、`domain.numbered`、`domain.semantics.Target` |
| `project`、`profiles`、`parser` | 加载函数位于 `source` 下同名模块，配置类型位于 `domain.project`、`domain.layout` |
| `resources`、`render`、`frontmatter` | `preparation.resources`、`rendering.document`、`rendering.frontmatter` |
| `audit_fields`、`audit_cover`、`audit_content`、`audit_numbering` | `inspection.fields`、`inspection.cover`、`inspection.content`、`inspection.numbering` |
| `audit_layout`、`audit_package` | `inspection.sections`、`inspection.pagination`、`ooxml.package` |
| `word_styles`、`style_names`、`word_xml` | `ooxml.styles`、`ooxml.style_names`、`ooxml.xml`，命名约定在 `domain.conventions` |
| `images`、`math`、`cover_docx`、`cover_import` | `ooxml.images`、`ooxml.math`、`ooxml.cover`、`ooxml.cover_import` |
| `word_layout`、`word_layout.ps1` | `word.desktop`、`word.protocol`、`word/desktop.ps1` |
| `results.json_result` | `presentation.json_result` |

Python 和 PowerShell 资源须来自同一安装包。内部协议 v3 只让 Word 返回总页数，页数上下限由 Python 判断。CLI 的 JSON 版本保持不变。切换版本时同时更新 CLI 和 Skill。回退时恢复之前的完整安装包与匹配的 Skill，保留源稿、配置和已验收的 DOCX。工作区中遗留的开发版脚本不可单独复制到旧安装目录。
