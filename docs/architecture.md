# AgentDocxKit 架构

CLI 与写作 Skill 随同一个 wheel 分发。Windows 上的独立管理脚本负责安装、升级、恢复与回滚。文档生成与审计不依赖管理脚本。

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

[准备入口](../src/agentdocxkit/preparation/document.py)是检查、生成和带源稿审计共用的业务步骤。它读取清单，按命令行、项目清单、内置默认值的优先级选择版式。解析器每次只生成一个 `Chapter`，由项目加载器按清单顺序组装为 `Manuscript`。仅首章可提供标题和副标题。章节保留源路径，空章或缺章仍占据原序号。缺章时继续报告已读章节的局部错误，等全文齐备再判定全局引用。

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

## 稳定边界

- 外部项目通过 CLI 和 JSON 集成。Python 包内模块为实现细节。
- 带源稿审计同时核对内容、结构和构建版式指纹。缺少指纹或前缀不匹配时须重建。未指定源稿时只检查可从成品读取的证据。
- Python 与 PowerShell 资源须来自同一安装包。内部协议 v3 由 Word 采集页数，Python 判断页数上下限。
- [发布检查](../scripts/check_release.py)验证源码包、两种构建路径下的 wheel、隔离安装和 Windows 部署。正式发布须通过桌面 Word 实测。操作步骤见[开发与测试](../README.md#开发与测试)。
