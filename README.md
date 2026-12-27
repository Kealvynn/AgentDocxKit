# AgentDocxKit

从 Markdown 生成可继续编辑的 DOCX。支持标题层级、列表、图表、Word 原生公式、代码清单、题注和可更新的交叉引用。

## 命名与升级

项目与 [GitHub 仓库](https://github.com/Kealvynn/AgentDocxKit) 使用 AgentDocxKit。安装包、Python 模块、命令和 Skill 标识统一为 `agentdocxkit`。可用 `python -m agentdocxkit --version` 核对当前解释器中的版本。

**0.10.0 架构重构与交付验证**　保留 Markdown、TOML、四个 CLI 命令和 JSON 版本。优化多图文档生成，防止强制输出覆盖图片和校标，严格核对正文、目录和图表题注。内部 Python 模块已按职责重组，桌面 Word 适配层须与 CLI 配套升级。脚本导入和资源位置见[架构与迁移说明](docs/architecture.md)，审计结果及性能对照见[重构记录](docs/refactor-audit.md)。

**0.9.3 编号、目录与交付验收**　代码题注的 Word 分类和 JSON 中的 `evidence.sequences` 键由 `Listing` 改为 `代码`。英文显示文案仍可配置，序列名称固定，旧稿含代码题注时需重建并刷新。启用目录时，合稿后须有可收录条目。`refresh` 沿用 JSON v2，`reference_fields` 仅统计保存后目录外的 REF，PAGEREF 与更新次数分列，见[验收说明](skills/agentdocxkit/references/workflow.md#怎样判读-json)。

**0.9.2 Word 交叉引用**　图、表、公式使用中文 SEQ 序列，公式编号另有可见书签。参考文献改用 Word 原生列表编号。Markdown 与 TOML 沿用原格式。旧 DOCX 需从源稿重新构建再刷新。读取审计 JSON 的脚本请同步调整 `evidence.sequences` 的键名，文献不再计入 SEQ 总数。

**0.9.1 外部封面**　在清单的 `[cover]` 下单独指定 `docx = "cover.docx"`，不可混用自动封面字段。提供单节单页、静态图文和表格，避免浮动图、域、链接和文本框。先修改源封面再重建，刷新后用 `audit --source … --require-word` 核对实际内容与单页分页，并人工对照首页。[可运行示例与限制](skills/agentdocxkit/references/project.md#外部-docx-封面)

**0.8.0 破坏性变更**　`refresh --format json` 固定使用 v2，删除脚本中的 `--json-version` 参数，读取 `word_refresh.status`。其余命令的 JSON 仍为 v1。正式验收（`audit --source … --require-word`）只接受当前版式指纹前缀。缺少有效前缀时请从源稿重建并刷新。Markdown 和 TOML 格式不变。

## 安装与运行

需要 Python 3.12 或更高版本。从项目目录运行 `uv tool install .` 可在其他目录使用 `agentdocxkit`。也可以用 `uv build --wheel` 构建本地安装包。示例中的 `--force` 会替换同名输出，运行前确认无需保留旧稿。随仓库提供的 Skill 要求安装与当前源码版本匹配的 CLI。样式分页属性详见[分页复核](skills/agentdocxkit/references/troubleshooting.md#分页复核)。

```powershell
agentdocxkit check 源稿.md
agentdocxkit build --force 源稿.md -o 基础稿.docx
agentdocxkit check 源稿.md --profile 版式.toml
agentdocxkit build --force 源稿.md --profile 版式.toml -o 定制稿.docx
agentdocxkit audit 定制稿.docx --source 源稿.md --profile 版式.toml --format json
agentdocxkit check 报告.toml --format json --show-profile
agentdocxkit build --force 报告.toml -o 成品.docx --format json
agentdocxkit refresh --force 成品.docx -o 验收稿.docx
agentdocxkit audit 验收稿.docx --source 报告.toml --require-word --format json
```

`check` 校验源稿及版式，`--show-profile` 可在 JSON 中展开最终配置。`build` 使用同一套校验，`--force` 可替换已有成品。`audit` 读取 DOCX 的分节设置、样式和域，检查域与引用书签结构、表格网格、嵌入图片及链接关系。实际分页需要加 `--word` 或 `--require-word`。使用 `--source` 时，检查章外多余内容，按章比对标题层级、段落、列表、题注、公式、图片、表格单元格、代码与文献条目。

使用命令行版式时，`check`、`build` 和 `audit --source` 共用同一个 `--profile`。新版将版式摘要写入 DOCX 的 identifier，审计发现不一致会报错。正式验收使用 `--source` 和 `--require-word`，缺图占位将阻止通过。

报告清单按顺序列出章节，适合已有分章稿件。图片和相对链接以引用它们的章节为基准。版式按命令行 `--profile`、清单版式、内置版式的顺序选取。 [构建与交付验收](skills/agentdocxkit/references/workflow.md)

## 源稿与版式

按[版式参考](skills/agentdocxkit/references/layouts.md)选择基础值与项目覆盖项。复建现有文档时，按[复用已交付报告](skills/agentdocxkit/references/troubleshooting.md#复用已交付报告)核对来源、人工修改和分页。

Markdown 保存内容、结构和稳定引用标识。页面、字体、标题编号、图表称呼、题注位置、表格样式和分页由版式 TOML 控制。省略 `--profile` 时使用通用基础版式。项目清单 TOML 必须声明 `schema_version = 1` 和按顺序排列的 `sources`。版式 TOML 声明版本后只需填写要调整的字段。

基础版式采用 A4 常规页边距。正文为宋体小四，1.5 倍行距，首行缩进 2 字符，段前段后 0 行，两端对齐。一级标题三号居中另页，二级四号左对齐，三级起小四左对齐。依次编号「一、」「1」「1.1」「1.1.1」，下级随上级重启。

默认正文页码居中从 1 开始，图表编号与题名间隔两个空格，参考文献另页并入目录。正文至少有两个允许入目录的一级标题时自动生成两级目录。自定义版式请查阅[默认行为与选择](skills/agentdocxkit/references/layouts.md)。

- [Markdown 语法与引用](skills/agentdocxkit/references/source-format.md)
- [版式字段与配置规则](skills/agentdocxkit/references/layouts.md)
- [完整源稿示例](skills/agentdocxkit/assets/single-report/report.md)
- [含封面、自动目录和正文页码的分章示例](skills/agentdocxkit/assets/course-report/report.toml)
- [新建项目骨架](skills/agentdocxkit/assets/starter/)与[分章、封面和检查项配置](skills/agentdocxkit/references/project.md)
- [单篇连续排版和五级编号](skills/agentdocxkit/assets/single-report/layout.toml)、[实验章号与一级目录](skills/agentdocxkit/assets/course-report/layout.toml)

用同一份 Markdown 切换版式时，源稿中的稳定标识保持原样。生成器会按所选版式更新题注、编号和正文引用。在桌面 Word 中用 `Ctrl+A`、`F9` 更新正文域。中文 Word 的交叉引用可从「图」「表」「公式」中选择目标，公式编号另有可见书签。文献使用原生编号列表，在「编号项」中选「段落编号」。旧文档需从源稿重建才能切换到这些结构。

## Codex 写作 Skill

Windows 完整安装需要 uv 和 Python 3.12+。下载可信的发行 wheel 后，在普通 PowerShell 中运行。首次使用 uvx 提供独立启动环境，后续使用保留在工具环境外的管理脚本。

```powershell
$wheel = (Get-Item .\agentdocxkit-0.11.0-py3-none-any.whl).FullName
uvx --python 3.12 --from $wheel agentdocxkit manage apply $wheel
agentdocxkit manage status
```

安装后在 Codex 中用 `$agentdocxkit` 调用。保留 Python 解释器和 uv 工具目录。以下操作按需单独运行。指定版本需要 GitHub CLI 和已发布的正式资产，下载时校验 GitHub 提供的 SHA-256。

```powershell
$manager = "$HOME\.agents\agentdocxkit\manage.py"
python $manager apply $wheel
python $manager apply 0.11.0
python $manager rollback
python $manager recover
```

用独立 Python 执行变更，避免 Windows 占用正在更新的启动器。安装状态、管理脚本、wheel 和 Skill 备份保存在 `~/.agents/agentdocxkit`。上一套 uv 环境及启动器在原位置旁暂存，回滚无需重新下载依赖。recover 仅处理未完成的切换。网络中断或文件被占用时，先关闭相关进程，运行 recover，再检查 status。

仅支持接管与官方 0.10.0 匹配的完整旧安装。旧版本回滚后可继续使用独立管理脚本。仅需 CLI 时可单独用 uv tool install 安装 wheel。请勿混用两种安装方式。已有单独 CLI 时先核实来源并备份，使用 uv tool uninstall agentdocxkit 卸载后再完整安装。检测到本地改动时先将改动另存到项目目录，恢复原文件后重试。生成结果请放在 Skill 目录之外。

## 开发与测试

开发环境使用 `uv sync --locked`，日常运行 `uv run --locked python scripts/check_release.py --quick`，只执行单元测试。按模块筛选可用 `uv run --locked python -m unittest discover -s tests -p test_workflow.py`。本地验收副本放在 `.qa/`，构建的安装包放在 `dist/`。

### 回归验证的范围

- 主仓库维护生成器、写作 Skill、公开示例、最小回归测试和合成性能测试。常规 CI 不需要旧版资产。正式发布还需将 0.10.0 的官方 wheel 与源码包放在 dist/v0.10.0，或通过 --legacy 指定目录。
- 完整业务文档、原始数据、历史交付件、按项目批准的预期与运行记录保存在项目自己的环境中。需要外部回归时使用安装后的 CLI 和 JSON 输出。发现缺陷后，用脱敏最小样例在主仓库复现并修复，再按原项目要求复验。
- 交付看当前任务的约束和实测结果。例如，正确检出页数越界可以通过测试，这份报告的交付验收仍然失败。

### 合成规模测试

运行 `uv run --locked python scripts/benchmark_synthetic.py`，默认测 10、100、500 节，每项 3 次。可用 `--sizes 100 500 2000 --repeat 5` 扩大规模。每节含标题、正文、引用、列表、表格和公式。两组分别在前 10 节或全部章节插入同一张小图，10 节时合并。输出 CSV 按 check、build、audit --source 列出含启动的耗时中位数（秒）与各次进程峰值工作集的最大值（MiB）。样本在临时目录中生成并自动清理。

这套基准用于比较图文混排规模，不涵盖纯文本、不同大图的解码成本或 Word 实排。建议同机串行比较，日常交付耗时另用实际项目测量。

### 准备与审计

`preparation.document.prepare()` 合并分章源稿，`preparation/validation.py` 收集语义和资源请求。章节缺失时继续报告可读章节的局部错误，待全文齐备后判定缺失引用。`resources.py` 在单次准备中复用解码结果和公式转换。渲染和源稿比对共享角色与题注规则，审计从实际 DOCX 独立读取内容、域和布局证据。

新增诊断使用大写下划线字符串常量，同步更新[诊断排查表](skills/agentdocxkit/references/troubleshooting.md#常见诊断)，每个代码出现一次。发布检查从 Python 和 Word 脚本提取代码，比对源码和发行包内的表格。诊断含义仍需人工复核。

### 发布检查

发布检查以源码版本和 pyproject.toml 为准，分别核对 wheel 和源码包中的版本、Python 要求、运行依赖、MIT 许可声明、[许可证全文](LICENSE)、署名和仓库地址。

在仓库根目录执行。CI 使用 uv 0.13.7 和 Python 3.12，开发依赖和构建后端由 `uv.lock` 锁定。Windows 受限工作区先按下方说明设置外部虚拟环境。

```powershell
# 基础检查，明确记录 Word skipped
uv run --locked --python 3.12 python scripts/check_release.py
# 候选版本实测，须在安装桌面 Word 的普通 Windows 交互会话运行
uv run --locked --python 3.12 python scripts/check_release.py --require-word
```

两条命令都运行 Ruff、单测和分支覆盖率检查，从源码包构建 wheel，再用全新虚拟环境安装锁定的运行依赖及该 wheel。检查默认 TOML 和 PowerShell 资源，对比源码包、wheel 和 Windows 实际部署的 Skill，校验说明文档的本地链接，再分别运行项目骨架、单篇和分章示例的 check、build 和 audit --source。仓库 README、TODO、docs 和 Skill 的 Markdown 本地链接须能解析，片段按常规标题检查，支持中文和重复标题后缀。发行包中的 Skill 单独检查，不能依赖仓库外部文件。文档链接和图片使用 Markdown 语法，原始 HTML 的 href 和 src 会被拒绝。覆盖率仅统计单测主进程中的 agentdocxkit 源码和分支，记录 coverage 版本，不合并 CLI 子进程或 Word 测试，不设百分比门槛。检查用安装包和示例输出位于临时目录，结束后清理。

严格模式继续使用新安装的 wheel 执行桌面 Word 集成测试。集成测试集为空、存在跳过项或有失败时，严格模式都会中止。测试期间会保持另一份临时未保存文档打开，核对文档内容及实例仍可访问。只有基础检查和 Word 均显示 passed 且命令退出 0 才算通过。测试依赖课程示例的字体和分页环境，页数变化需核对原因。内部 Python 与 PowerShell 协议独立于 CLI JSON，必须配套安装，协议异常时禁止发布刷新副本。

[GitHub Actions 工作流](.github/workflows/release-checks.yml) 在 push 和 pull request 运行基础检查。从默认分支手动运行 Release checks 并勾选 `require_word` 时，受保护的 Word 作业在同一环境运行基础检查和实测，只构建一次。其他分支的实测请求将被拒绝。仓库需先配置受保护的 `word-release` 环境，限制默认分支并启用审批，使用专用、隔离且在交互会话中运行的 Windows 自托管 runner，标签为 `desktop-word`。不要将个人日常办公环境作为公共仓库的 runner。若没有可用 runner，可在本地受信任的 Windows 环境执行相同的严格命令并记录提交和结果。跳过或排队均不能计作正式通过。

### 提交前检查

每次新克隆仓库后执行一次。Windows 受限工作区可先设置下方示例中的环境变量，并在后续开发终端沿用同一路径。

```powershell
# 仅在项目内虚拟环境受限时启用下一行
# $env:UV_PROJECT_ENVIRONMENT = Join-Path $env:LOCALAPPDATA 'AgentDocxKit\dev-venv'
uv sync --locked
uv run --locked pre-commit install
uv run --locked pre-commit run --all-files
```

提交时 Git 对暂存的 Python 文件依次运行 Ruff 安全修复和格式化。钩子使用现有环境，更新锁文件后请重新执行 `uv sync --locked`。若文件被修改，提交会暂停。用 `git diff` 检查修改，按需用 `git add -p` 重新暂存，再次提交。无法自动修复的错误需手动处理。

运行 `uv run --locked mypy` 检查整个 src/agentdocxkit 包。发布检查使用相同范围，提交钩子继续只运行 Ruff。

全仓只读检查可分别运行 `uv run --locked ruff check .` 和 `uv run --locked ruff format --check .`。

### 生成与 Word 往返回归

在安装桌面 Word 的 Windows 普通用户环境运行以下命令。若项目目录带低完整性标签，项目内的 `.venv` 也可能受限。可在普通用户终端将 `UV_PROJECT_ENVIRONMENT` 指向工作区外专用的虚拟环境，再运行 `uv sync --locked` 和下方命令。详见 [Windows 受限工作区](skills/agentdocxkit/references/troubleshooting.md#windows-受限工作区)。第一条单独运行源码版的报告往返、篇幅越界、相邻表格与代码框及超时清理测试，不包含独立 Word 实例检查。第二条使用本地 Open XML SDK 2.x 对构建稿按 Office 2013 模式校验，环境变量指向本机的 DocumentFormat.OpenXml.dll。

~~~powershell
uv run --locked python tests/integration/word_roundtrip.py
./tests/integration/validate_openxml.ps1 -Sdk $env:OPENXML_SDK_DLL -Documents ./成品.docx
~~~

在 Windows 上给发布检查追加 `--openxml-sdk "$env:OPENXML_SDK_DLL"` 可用本地 SDK 2.x 按 Office 2013 校验四份打包示例构建稿。未指定时明确记录 skipped，指定后加载失败或出现校验错误均中断发布检查。严格 Word 检查会先用退出码 1 的临时测试入口确认 PowerShell 能传递失败，再执行真实往返。

分别记录构建稿和 Word 刷新副本的 SDK 结果。部分 Word 版本保存时会添加旧版 SDK 无法识别的兼容设置，例如 useWord2013TrackBottomHyphenation。保留校验器原始输出，并核对出错部件与节点。

### 发布追溯和权限

开发检查允许未提交修改。准备正式发布时，从干净、已打对应版本标签（标签格式为 v 加源码版本）的可信检出执行 `uv run --locked --python 3.12 python scripts/check_release.py --release`。该模式强制 Word 实排，前后检查 HEAD 和工作树。保存完整日志，核对 Build provenance 中的版本、Git 对象格式、提交、标签、工作树、锁文件摘要和 Hatchling 版本，以及 Artifacts SHA-256 中的两个产物摘要。正式验收通过后在 dist/v版本号 下保留本次 wheel 与源码包，两个产物在暂存目录核对摘要后整组保存。已有版本目录必须恰好包含这两个文件。额外文件、缺失文件、链接目录或任一摘要不符都会停止，保留原目录。交付使用该 wheel，二次构建需重新比对摘要。发布检查在锁定环境使用 uv build --no-build-isolation，普通 uv build --wheel 默认隔离解析后端，两次构建不保证逐字节一致。

升级 Actions 时对 actions/checkout 和 astral-sh/setup-uv 分别运行 git ls-remote https://github.com/OWNER/REPO.git refs/tags/v6，核对上游版本、变更和实际提交，再同步替换两个作业的完整 SHA。保留 contents: read 和 persist-credentials: false。外部 PR 在托管机运行，审批前检查工作流与构建脚本，不注入密钥。启用桌面 runner 前须限制 runner 组仅允许可信默认分支工作流，审查所有外部贡献者、环境审批、凭据和会话隔离。无法落实时保持本地实排。
