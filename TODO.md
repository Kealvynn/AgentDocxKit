# AgentDocxKit 长期 TODO

**本轮目标**　从项目清单导入可编辑的单页 DOCX 封面，保持原有项目可重建，并能发现封面过期、成品删改、跨页和页眉页脚泄漏。

**当前进度**　阶段 0、1 各完成 4/4，阶段 2、3 各完成 5/5，阶段 4、5 各完成 4/4，[v0.9.0](https://github.com/Kealvynn/AgentDocxKit/tree/v0.9.0) 已完成标签发布与本机正式验收。配置、实现边界及诊断见 [外部封面设计](docs/cover-docx-design.md)。

**记录规则**　每项完成后再勾选。每阶段在本节末尾追加日期、提交、实际命令、结果及证据位置，区分源码测试、DOCX 结构检查、Word 实排和人工对照。缺少运行环境时保留未验证项。

## 阶段 0 · P0 · 确定导入方案与支持边界

- [x] **0.1 样本**　只读盘点可用学校封面，记录文本框、浮动图、域、主题和页眉变体。制作含校标、表格、页眉页脚的公开合成样本及末尾表格变体。
- [x] **0.2 原型**　在完整报告前插入独立封面节，覆盖不同纸张、紧贴页底的末段、末尾表格、仅表格和仅图片。验证没有多余空白页，正文编号和布局与无封面对照一致。
- [x] **0.3 Word 往返**　打开、刷新、保存、重开，核对无修复提示。记录 Word 版本、字体、主题颜色、锚点位置、图片重编码、分页、页眉页脚及可编辑性。
- [x] **0.4 决策**　记录前插与节边界能否满足要求。仅在失败时验证替代路径。明确浮动图、链接、域、奇偶页和图片比较的支持边界，回写设计并保留最小反例。

**退出条件**　有可复建的正例和失败样例、真实 Word 对照记录、唯一导入方案和明确拒绝清单。未经验证的保真能力不得写入使用承诺。

### 阶段 0 验收记录 · 2026-12-22

- 规划提交本地 7f73f8a、远端 e486b74，[Actions 51094096210](https://github.com/Kealvynn/AgentDocxKit/actions/runs/51094096210) 通过。阶段 0 实验基于此提交，未改动 CLI。复建命令、样本范围与限制见 [设计文档第 7 节](docs/cover-docx-design.md)。
- 选定内存前插、独立 1 磅分节段落、首节范围识别。取消额外封面书签。首版拒绝浮动图、链接和域。保留主题色漂移、自然溢出两种反例。
- Ruff 实验脚本检查通过。桌面 Word 16.0.17932 对 12 份输入刷新、另存和重开。四种单页封面均生成 7 页，正文从物理第 4 页、打印第 1 页开始。六份合成报告各 50 个段落指标与基线一致，表格编辑和撤销通过。
- 本地证据在 .qa/cover-stage0/，包含 DOCX、PDF 和 comparison.png。两份参考文献页有微小像素差异，阶段 2 复核。提示关闭时无法人工确认弹窗，阶段 4 补可见窗口抽查。未执行全量发布、SDK 或私有报告实排，不计入后续阶段。

## 阶段 1 · P0 · 统一配置、资源准备与指纹

- [x] **1.1 配置**　解析两种互斥封面。覆盖空值、未知键、相对路径、不同工作目录、源稿元数据标题和单篇 Markdown 回归。
- [x] **1.2 准备**　一次读取和解析，按部件复用图片解码结果。缺失、损坏、空文档、多节、显式分页、禁止域、无效关系及不支持对象逐项构造反例，保留其他章节诊断。
- [x] **1.3 指纹**　使用同一资源快照计算摘要。验证旧项目指纹不变、同内容迁移路径不变、封面内容改变后指纹变化、失败时不产生误导性摘要。
- [x] **1.4 输出**　验证 build --force 也不能覆盖源封面，失败不改变输入、已有输出或遗留临时文件。

**退出条件**　check、build 和源稿审计共用准备结果。自动测试能检测重复读取、静默忽略不支持对象及旧指纹回退。

### 阶段 1 验收记录 · 2026-12-22

- 阶段 0 已提交，本地 0688f03、远端 7607231，[Actions 51096670375](https://github.com/Kealvynn/AgentDocxKit/actions/runs/51096670375) 通过。以下结果来自该基线上的阶段 1 工作树。
- 新增 tests/test_cover_docx.py 8 项回归。单次读取、解析、共享图片解码及逐处错误、相对路径、互斥字段、元数据定位、空文档、损坏关系、继承分页、指纹兼容和强制覆盖保护通过。
- 运行 `uv run --locked --python 3.12 python scripts/check_release.py --require-word --openxml-sdk "$sdk"`，使用 Office SDK 2.9.1。Ruff、mypy 29 个文件、隔离打包和三个示例通过。143 项单测中 142 通过，跳过的低完整性专项在沙箱通过（`python -m unittest discover -s tests -k low_integrity -v`，PYTHONPATH=src）。覆盖率 90%。三个构建稿 SDK 零错误，现有桌面 Word 回归 9/9，88.470 秒。见 .qa/cover-stage1.log。
- 另用 Word 16.0.17932 在 .qa/cover-stage1/ 创建六个输入变体。两份有效封面通过，四份反例逐项命中预期错误。另检查阶段 0 的 11 个源封面及另存副本。见 validation.log 和[设计文档第 8 节](docs/cover-docx-design.md)。
- 本轮没有进行外部封面成品导入、视觉验收或刷新稿 SDK 检查。阶段 2 接入导入后移除 build 的 COVER_DOCX_PENDING 分支，保留输出冲突测试。阶段 3 接入内容比对后再解除源稿审计限制，并更新临时诊断和对应测试。

## 阶段 2 · P0 · 实现封面导入和节隔离

- [x] **2.1 渲染**　按阶段 0 结论接入唯一导入路径，抑制重复标题页，保留摘要、目录、正文起点、参考文献及原子保存。
- [x] **2.2 依赖**　复制有效样式、主题依赖、编号、表格和图片。验证同名样式、同编号 ID、跨部件同名 rId、重复引用、书签冲突及正文列表重启。
- [x] **2.3 节**　验证封面页面设置独立，紧随其后的节断开必要继承，保留已有正文页脚。覆盖默认、首页、奇偶变体及正文后续节。
- [x] **2.4 组合**　摘要有无 × 目录有无四种组合，另测禁用页码、自定义起始页、首章段前分页。无封面和极简封面各保留对照。
- [x] **2.5 结构**　对合成封面构建稿运行 Open XML SDK，确认关系可解析、无新增结构错误，导入失败不发布半成品。

**退出条件**　所有支持组合均可生成、打开和编辑。源封面保持不变，正文与基线的差异仅限预期节边界及物理页偏移。

### 阶段 2 验收记录 · 2026-12-22

- 阶段 1 已提交，本地 c50be75、远端 e5021a7，[Actions 51098683402](https://github.com/Kealvynn/AgentDocxKit/actions/runs/51098683402) 通过。以下为该基线上的阶段 2 工作树。
- 新增 5 项专项回归，外部封面共 13 项。运行 `uv run --locked --python 3.12 python scripts/check_release.py --require-word --openxml-sdk "$sdk"`。Ruff、mypy 30 个模块、隔离打包、三个示例和 SDK 通过。148 项单测中 147 通过，低完整性专项在沙箱单独通过（PYTHONPATH=src，`python -m unittest discover -s tests -k low_integrity -v`）。覆盖率 90%。桌面 Word 9/9，96.104 秒。见 .qa/cover-stage2-final.log。
- 用 cover_probe.py --build、cover_word.ps1、cover_compare.py 复核综合、仅表格、仅图片、近页底和溢出样本。另验证四种前置页组合、列表重启、打印页码及目录。九份构建稿 SDK 零错误。九份 Word 另存稿和无封面对照另存稿均有相同的一项 SDK 枚举错误。详见[设计文档第 9 节](docs/cover-docx-design.md)及 .qa/cover-stage2-final/。
- 另用阶段 1 的 accepted.docx 实测 CLI build、refresh 成功，构建稿 SDK 零错误。audit --source 按预期拒绝确认交付。阶段 3 比较真实内容，阶段 4 检测溢出。未执行私有基准或正式发布。

## 阶段 3 · P0 · 验证交付稿实际内容

- [x] **3.1 边界**　复用节位置和正文起点。删除首节、移走分节符、吞入摘要或目录须失败，正文末尾新增合法节仍通过。
- [x] **3.2 内容**　从成品读取有序块、文字、图片、表格及有效页眉页脚。用 Word 刷新后的正常副本验证不会因 run 拆分或关系重排误报。
- [x] **3.3 反例**　保留 identifier，分别修改姓名、学号，删除表格、页眉、校徽，等量替换图片，插入禁止域，恢复正文对封面的继承。每例断言诊断及位置。
- [x] **3.4 过期**　只修改源封面，成品保持不变，验证指纹不匹配。重建后通过。无 --source 时明确可验证范围。
- [x] **3.5 全局检查**　损坏页眉表格或图片关系必须失败。封面对象不污染正文表格、章节、引用、标题和目录计数。

**退出条件**　每个反例单独失败且原因正确，正常构建稿与刷新稿均通过源稿结构比对。

### 阶段 3 验收记录 · 2026-12-22

- 阶段 2 已提交，本地 6c6397b、远端 1e9784e，[Actions 51101517783](https://github.com/Kealvynn/AgentDocxKit/actions/runs/51101517783) 通过。本节记录该基线上的阶段 3 工作树。
- 运行 `uv run --locked --python 3.12 python scripts/check_release.py --require-word --openxml-sdk "$sdk"`。Ruff、mypy 31 个模块、隔离打包及三个示例通过。154 项单测中 153 通过，低完整性专项在沙箱单独通过（PYTHONPATH=src，`python -m unittest discover -s tests -k low_integrity -v`）。整体覆盖率 90%，audit_cover.py 为 95%。桌面 Word 回归 10/10，100.996 秒。日志 .qa/cover-stage3-final.log。
- 封面专项 19 项通过。另比对 10 份构建稿及 10 份 Word 另存稿。7 页综合稿执行 build → refresh → audit --source … --require-word 通过，Word 修改表格另存后指纹未变，审计退出 2 并准确定位第 3 块第 2 行第 2 列。见 .qa/cover-stage3/ 和[设计文档第 10 节](docs/cover-docx-design.md)。
- 三份内置示例和综合稿的构建稿 SDK 零错误。未重新验证另存稿 SDK 兼容问题，保留阶段 5 任务。溢出样本在本阶段只核对内容，阶段 4 需验证单页自动判定。未运行私有基准或正式发布。

## 阶段 4 · P1 · 桌面 Word 实排与视觉复核

- [x] **4.1 协议**　采集节起始物理页，在 Python 侧判定。同步私有协议和测试，覆盖证据缺失、格式错误、超时、Word 不可用及严格模式。
- [x] **4.2 分页**　单页正例通过，构造无显式分页但内容溢出的封面，验证 WORD_COVER_PAGES。连续分节共享页面、意外空白页不得通过。
- [x] **4.3 交付**　按设计文档四命令跑通公开样例。正文增删后重新构建刷新，核对目录不含封面、打印页码及交叉引用正确。
- [x] **4.4 视觉**　同机对照源封面与刷新稿首页，记录文字换行、校标、表格、页眉页脚、首个后续页和正文第一页。记录未覆盖模板。

**退出条件**　桌面 Word 正反例均有证据，明确区分单页实排和视觉保真。Word 跳过不能关闭本阶段。

### 阶段 4 验收记录 · 2026-12-23

- 阶段 3 已提交，本地 8a27948、远端 aad0d1d，[Actions 51104582739](https://github.com/Kealvynn/AgentDocxKit/actions/runs/51104582739) 通过。以下结果对应阶段 4 工作树。
- `uv run --locked --python 3.12 python scripts/check_release.py --require-word --openxml-sdk "$sdk"` 通过。Ruff、mypy、打包、隔离安装正常。155 项源码测试中 154 项通过，低完整性测试在沙箱内用 `python -m unittest discover -s tests -k low_integrity -v` 单独通过，覆盖率 90%。桌面 Word 10/10 通过，耗时 111.447 秒。日志在 .qa/cover-stage4.log。
- SDK 2.9.1 检查三份内置示例和五份实验构建稿均零错误。另存稿兼容性保留阶段 5。未发布或运行私有基准。
- 按设计第 11 节完成四命令交付、增补、溢出、共页及空白页验证。运行 `scripts/experiments/cover_word.ps1 -Directory .qa/cover-stage4` 和 `python scripts/experiments/cover_compare.py .qa/cover-stage4`，复核综合稿全部 7 页。证据在 .qa/cover-stage4/ 的 *-audit.json、boundary/、comparison.png、PDF 和 word.log。

## 阶段 5 · P1 · 示例、回归和发布

- [x] **5.1 文档**　同步 README、SKILL.md、project、layouts、troubleshooting 及 starter 注释，说明互斥配置、先修改源封面再重建、支持限制和验收范围。
- [x] **5.2 打包**　提供无个人信息的合成示例，验证发行包内资源、链接、诊断表和最低 CLI 版本。隔离安装后复建新示例及 starter、single-report、course-report。
- [x] **5.3 回归**　运行全量基础检查、严格 Word 测试和 SDK 检查，明确 SDK 覆盖了哪些构建稿和刷新稿。复核 Word 另存稿与无封面对照的 useWord2013TrackBottomHyphenation 枚举错误，记录 SDK 版本与判定。私有 Benchmark 三个案例另记结果，不把私有资源引入公开 CI。
- [x] **5.4 发布**　确定版本并同步元数据。按仓库流程在干净版本标签执行正式验收，核对 CI、提交、版本、wheel 和源码包摘要，记录未验证项与发布结论。

**退出条件**　功能、限制与实际证据一致。只有正式检查通过才记录发布完成。

### 阶段 5 验收记录 · 2026-12-23

- 阶段 4 已提交，本地 07eccac、远端 5b2736a，[Actions 51106099779](https://github.com/Kealvynn/AgentDocxKit/actions/runs/51106099779) 通过。
- 隔离安装 0.9.0，检查源码包内 21 个 Skill 文件、最低 CLI 版本及四份示例。执行下方基础命令并附加 SDK 路径，构建稿全部通过。另对同一报告三种封面组合运行 build、refresh、audit --source … --require-word 和 validate_openxml.ps1，结果见设计第 12 节与本地 .qa/cover-stage5/sdk.log。
- 私有库运行 scripts/benchmark.py --all --require-word --cli 指向开发环境 0.9.0，仅在内存移除废弃的 --json-version 2。首次暴露 Word 公式分页标记误报，已补最小回归。复测结构 3/3，实排两份 35 页通过，导航 28 页只触发总页数要求 30–35，交付失败，符合已知预期。基准版本 0.7.0，整体 REVIEW，退出 3。未改基线、未做私有视觉复核。原始结果仅在私有库 runs/20261223-001611-oxu55r8z/。

- 正式验收在干净的 SHA-256 发布检出执行下方第三条命令，SDK 使用本机 2.9.1。标签 v0.9.0 指向 ec11d3d，本地 SHA-1 对应 dbe2abf，所有受跟踪文件内容一致。已将 DOCX 标记为二进制，避免 Git 文本转换破坏示例。[分支 CI](https://github.com/Kealvynn/AgentDocxKit/actions/runs/51107684323) 和[标签 CI](https://github.com/Kealvynn/AgentDocxKit/actions/runs/51108314770) 均通过基础检查。云端未运行 Word。
- Ruff、mypy 通过，156 项源码测试中 155 项在正式环境通过，另 1 项低完整性测试在沙箱单独通过。覆盖率 90%，分支 1570/1862。桌面 Word 10/10，126.811 秒。完整日志 .qa/cover-stage5-release.log。已核对 dist/v0.9.0/ 内两个产物的摘要和源码包内封面原始字节。发布范围为 Git 标签与本地发行包，未上传 PyPI。

| 产物 | SHA-256 |
| --- | --- |
| agentdocxkit-0.9.0-py3-none-any.whl | `b79770f018c55a453f8ff2d80d941dcd6da602476ca9251d185332d4e5e38116` |
| agentdocxkit-0.9.0.tar.gz | `56bdd61b9d51679924b74361d026323e607a03bdafed6ae9d4adf47e2e9c5f34` |

## 验证命令

从仓库根目录执行，按当前阶段选用。最后一条仅用于已打标签的干净发布检出，需配置本机 SDK 路径。

```powershell
uv run --locked --python 3.12 python scripts/check_release.py
uv run --locked --python 3.12 python scripts/check_release.py --require-word
uv run --locked --python 3.12 python scripts/check_release.py --release --openxml-sdk "$env:OPENXML_SDK_DLL"
```

## 历史与独立条件任务

0.8.0 六阶段记录可用本地 `git show 5d62691:TODO.md` 或发布仓库 `git show bd0502b:TODO.md` 查看。旧版验收不能作为本轮外部封面的通过证据。以下任务按条件启动，不阻塞本轮原型。

- [ ] **C.4 CI 维护**。升级并固定支持 Node.js 24 的 setup-uv，复核 Windows 基础检查。v0.9.0 标签任务已通过，仍有 Node.js 20 弃用提示。
- [ ] **C.1 Git 迁移**。安排维护窗口后，将本地 SHA-1 工作树迁至远端 SHA-256。保留未提交文件、忽略文件和钩子，核对内容并验证正常 fetch、pull、push 后再停用发布副本。
- [ ] **C.2 云端实排**。确有云端严格验收需要且0.8.0 阶段 5.1 已完成时，部署专用 Windows 交互式 runner 和受保护的 word-release 环境，手动验证成功与失败路径。此前继续本地实排。
- [ ] **C.3 性能**。约定日常报告预算并稳定超预算后，用 scripts/benchmark_synthetic.py 和同机剖析定位图片 ID、样式查找成本。仅保留收益明确且不损害 ID 唯一性、关系、内存和小稿速度的优化。
