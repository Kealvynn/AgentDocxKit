# AgentDocxKit 长期 TODO

2026-12-22 · 0.8.0 已发布 · 原基线 0.7.1（5ecf753）

目标是让写作 Agent 从分章 Markdown 和 TOML 重建可编辑文档，依据可信的结构、源稿比对和 Word 结果判断交付条件。任务编号对应 12 月 22 日独立审计，优先级按实际影响调整。每阶段单独验证和记录，保留 prepare()、原子发布、私有 Benchmark 隔离和独立审计。

## 阶段 1 · P0 · 修复验收与发布缺口

- [x] 1.1（P2-04）复现 Python 忽略独立 profile。共用 CLI 和库参数规则，缺少 source 时在打开 DOCX 前拒绝，保留 CLI 退出 2。
- [x] 1.2（P2-03）保留 sdist 显式范围，在解包前逐项核对 Git 跟踪的 Skill 文件路径及工作树字节，阻止临时文件混入。
- [x] 1.3 覆盖合法组合、缺失和冲突版式，变异归档验证遗漏、额外、内容变化与重复条目，错误指出文件。
- [x] 1.4 运行全量发布检查、三个示例、SDK 和桌面 Word，记录跳过项及验收边界。

### 阶段 1 验收记录 · 2026-12-22

完成 4/4，本地 f79576d，远端 7de07bd，GitHub Actions 51043641500 通过。日志保存在本地 .qa/dec22-p1.log。

- 修复前独立 profile 未触发异常。test_audit_profile_requires_source 现验证 API 抛出 ValueError、CLI 退出 2、正常比对及 DOCX_PROFILE_MISMATCH。
- test_sdist_skill 覆盖正常归档与四类变异。实际 sdist 核对 19 个文件通过，隔离安装及三个示例构建和源稿审计通过。
- 在下方基础命令追加 `--require-word --openxml-sdk "$env:ProgramFiles\Microsoft Office\root\Office16\ADDINS\Microsoft Power Query for Excel Integrated\bin\DocumentFormat.OpenXml.dll"`，退出 0。Ruff 和 mypy 通过，124 项单测中 123 通过，低完整性用例在普通环境跳过，在沙箱单独通过。覆盖率 89%，分支 1292/1560。
- SDK 2.9.1 按 Office 2013 检查三个构建稿均零错误。桌面 Word 9/9 通过，含课程报告、连续页码、标题编号、保存后源稿与引用目标、超时清理和排版失败证据。未逐页人工检查，未对刷新副本执行 SDK，未打标签发布。

## 阶段 2 · P1 · 清理历史兼容

- [x] 2.1（P0-01）移除 refresh --json-version 和 v1 成功、异常分支。旧参数应明确拒绝，默认 v2 与其他命令现行协议保持稳定。
- [x] 2.2（P0-02）只读取当前版式指纹前缀。用旧前缀、摘要不符、缺失和正常稿验证严格验收，保留重建提示。
- [x] 2.3（P0-03）删除旧命名迁移教程和 legacy 示例，改用独立自定义英文题注与缺图文案用例，核对配置覆盖和指纹。
- [x] 2.4 同步 README、Skill、CLI 帮助、版本要求和破坏性变更记录。保留 TOML 版本、Word 协议和兼容模式的有效性检查。

### 阶段 2 验收记录 · 2026-12-22

完成 4/4，本地 d7f88b9，远端 f9fe020，GitHub Actions 51044751503 通过。未打标签、发布或更新全局安装。

- refresh 固定输出 JSON v2，传入 --json-version 1 或 2 均退出 2，其他命令仍为 v1。移除旧指纹识别和迁移示例。独立英文版式验证自定义题注和占位文案，域指令和书签保持一致。
- 按阶段 1 同一严格命令运行，日志 .qa/dec22-p2.log。Ruff、mypy、锁文件、打包隔离安装及 19 个 Skill 文件核对通过。124 项单测中 123 通过，低完整性专项在普通环境跳过、沙箱单独通过。覆盖率 89%，分支 1288/1556。
- 三个打包示例源稿审计通过，SDK 检查构建稿均零错误。桌面 Word 集成 9/9 通过（92.353 秒）。未逐页人工检查，未对刷新稿执行 SDK。
- 实测 build → refresh → audit --source … --require-word，日志 .qa/dec22-p2-word.log。对同一刷新稿修改 identifier，四份 Word 排版均通过。当前指纹退出 0，旧前缀与空指纹均退出 2 并报告 DOCX_PROFILE_MISSING，错误摘要退出 2 并报告 DOCX_PROFILE_MISMATCH。非严格源稿比对仍允许缺失指纹，不能据此判定可交付。

## 阶段 3 · P1 · 整理测试与输出边界

- [x] 3.1（P1-07）按 CLI、解析、版式、审计和 Word 协议迁移大测试类，共享临时项目工具。逐批对照测试清单，保留独立 XML 期望和变异样本。
- [x] 3.2（P1-03）提取共用文件发布逻辑，消除 Word 对 pipeline 的反向依赖。验证覆盖保护、失败清理和原件不变。
- [x] 3.3 建立四命令契约矩阵，覆盖成功、参数错误、文件异常、输出冲突、Word 缺失和严格失败，核对退出码、标准流和 JSON 字段类型。

### 阶段 3 验收记录 · 2026-12-22

完成 3/3，本地 76c4a77，远端 abcc13f，GitHub Actions 51045952877 通过。

- 将原测试文件的 72 项按能力分入七个测试模块，临时项目、CLI 和 XML 查询辅助放入 tests/report_support.py。与 .qa/p3-tests-before.txt 逐名比对保留原 124 项。72 个迁移方法中 70 个语法树相同，另两个调整了权限模拟位置和 Word 超时测试的公开入口。
- output.py 提供构建暂存流和共用发布函数。Word 刷新仍独立清理工作目录。新增并发写入保护及三项 CLI 契约测试，覆盖标准流、退出码、JSON 类型、输入缺失、实排跳过和严格拒绝。
- 按阶段 1 同一严格命令运行，日志 .qa/dec22-p3.log。Ruff、mypy（24 文件）、19 个 Skill 文件、隔离安装与三个打包示例通过。128 项单测中 127 通过，低完整性专项在普通环境跳过、沙箱单独通过。覆盖率 89%，分支 1288/1556。三个构建稿 SDK 零错误，桌面 Word 9/9 通过（88.898 秒）。未逐页人工检查或对刷新稿执行 SDK。
- 另用 course-report 实测 check → build → refresh → audit --source … --require-word，日志 .qa/dec22-p3-cli.log。7 页，结构与实排均通过。未授权覆盖时重复 build、refresh 均退出 1，两个文件字节不变且无暂存残留。

## 阶段 4 · P1 · 统一结果与审计架构

- [x] 4.1（P1-04）按命令定义结果和序列化边界，集中公共状态计算。以阶段 3 矩阵锁定外部行为。
- [x] 4.2（P1-05）沿现有 package、content 边界提取域、书签、链接及布局检查。各检查返回证据与诊断，由入口汇总。
- [x] 4.3 回放章节、SEQ、REF、页码、目录和标题编号变异，区分未请求、跳过、失败及通过，严格实排跳过不得交付。

### 阶段 4 验收记录 · 2026-12-22

完成 3/3，本地 4ec7da5，远端 03e9e7e，GitHub Actions 51047803756 通过。

- results.py 集中命令结果、异常及 JSON 序列化，CLI 负责执行与显示。对比阶段 3 和当前源码，在三个示例上运行 check --show-profile、build --force、audit --source、重复构建和同路径 refresh，15/15 退出码、标准错误及解析后的 JSON 一致。见 .qa/dec22-p4-diff.log。
- audit_fields.py 一次扫描正文及页眉页脚，章节与布局检查共用位置、域、书签和图片索引。audit_layout.py 负责节、样式和 Word 检查，诊断补充位置和标题、目录核对不再改写原始 Word 结果。audit.py 汇总结构、源稿和实排证据。
- 回放章节、SEQ、REF、页码、目录及标题编号变异。新增目录页码错位和状态优先级测试。未请求 Word 时不生成实排证据，非严格跳过保留结构结果，严格跳过或排版失败退出 2，Word 执行异常退出 1，已有结构错误时保持 2。
- 按阶段 1 同一严格命令运行，日志 .qa/dec22-p4.log。Ruff、mypy（27 文件）、19 个 Skill 文件、隔离安装及三个示例通过。130 项单测中 129 通过，低完整性专项在普通环境跳过、沙箱单独通过。覆盖率 89%，分支 1293/1554。三个构建稿 SDK 零错误，真实桌面 Word 9/9 通过（89.397 秒）。未对 Word 刷新稿执行 SDK，未逐页人工检查。
- 另用 course-report 跑通四命令，刷新 JSON v2，其他命令 v1。7 页，结构和 Word 实排均通过。重复输出保护、原件字节与暂存清理通过，见 .qa/dec22-p4-cli.log。

## 阶段 5 · P1 · 重构准备流程

- [x] 5.1（P1-01）分开语义分析与资源准备。保留章节相对路径、跨章引用延迟判定和独立错误汇总。
- [x] 5.2（P1-02）依据实际消费方分组 ReadyDocument 的语义与资源，验证重复图片、公式复用及每处源稿位置。
- [x] 5.3（P1-06）仅共享重复的角色与题注规则。渲染和成品读取分别实现，用变异稿防止相同错误被两端接受。

### 阶段 5 验收记录 · 2026-12-22

完成 3/3，本地 ea23baa，远端 3833bab，GitHub Actions 51048874857 通过。

- prepare() 仍为统一入口。语义遍历记录资源请求，随后单独准备资源。ReadyDocument 按 semantics 和 resources 分组，保留缺章时局部错误汇总与全局引用延迟判定。
- 图片按解析路径复用，公式按 LaTeX 原文在一次准备内复用成功和失败结果。验证跨章行内与独立公式只转换一次，失败分别定位到 a.md 第 1 行和 b.md 第 3 行。
- 共用段落角色与题注配置，成品仍从 XML 独立读取。移位表题、改掉列表样式均触发 DOCX_SOURCE_CHAPTER_CONTENT。三个示例与阶段 4 对比 15/15 一致，见 .qa/dec22-p5-diff.log。
- 严格检查见 .qa/dec22-p5.log。Ruff、mypy（28 文件）、19 个 Skill 文件、隔离安装及三个示例通过。132 项单测普通环境通过 131 项，低完整性专项跳过后在沙箱单独通过。覆盖率 90%，分支 1301/1560。三个构建稿 SDK 零错误，真实桌面 Word 9/9 通过（83.764 秒）。未对刷新稿运行 SDK，未逐页人工检查。
- course-report 另跑 check → build → refresh → audit --source … --require-word，7 页，结构和 Word 实排均通过。重复输出保护、原件字节和暂存清理通过，见 .qa/dec22-p5-cli.log。

## 阶段 6 · P2 · 工程完善与正式发布

- [x] 6.1（P2-01）核对诊断码、含义及 Skill 排查表，增加文档漂移检查。P2-02 已由 NUMBERED_BLOCKS 单点定义，出现重复再调整。
- [x] 6.2 验证全局安装备份、替换、失败恢复和 CLI 版本，避免旧资源残留。同步架构、开发和交付说明。
- [x] 6.3 干净版本标签执行 --release，验证发行包、SDK、桌面 Word 和 GitHub Actions。记录版本、提交、产物摘要和人工抽查范围。

### 阶段 6 验收记录 · 2026-12-22

完成 3/3。六阶段主线完成。独立条件任务仍按各自触发条件处理。

- 诊断表覆盖 Python 与 Word 脚本中的 94 个诊断码。检查缺项、过时项、重复和空说明。修复动作经源码核对，检查脚本不判断文字含义。
- v0.8.0 对应本地 SHA-1 3ac9155，发布副本与远端 SHA-256 a3725eda69d73bb6628d8f056cc989357c0aa57d7326559fe6c6c23134a07147。GitHub Actions 主分支 51049439838 和标签 51049951098 基础检查通过，云端 Word 按配置跳过。setup-uv 的 Node 20 弃用警告未阻断运行，后续按 README 核对上游 SHA 后升级。
- 在干净标签执行 `uv run --locked --python 3.12 python scripts/check_release.py --release --openxml-sdk "$env:OPENXML_SDK_DLL"`，传入 Office 本机 SDK 2.9.1 路径。前后版本与 Git 状态一致。日志 .qa/dec22-p6.log。
- Ruff、mypy（28 文件）、19 个 Skill 文件、隔离安装与三个打包示例通过。135 项单测普通环境通过 134 项，低完整性专项跳过后在沙箱单独通过。覆盖率 90%，分支 1301/1560。三个构建稿 SDK 零错误。桌面 Word 9/9 通过（94.281 秒）。
- 全局 CLI 从 0.7.1 升级至已验收 wheel 0.8.0。旧 Skill 备份到用户目录 .agents/skill-backups/agentdocxkit-74079a005bf545239bbd28de0d88d4dc。替换后 19 个文件逐字节一致。版本不匹配、旧资源残留及替换失败恢复由隔离测试验证。
- 使用全局 CLI 和已安装 course-report 执行 check → build → refresh → audit --source … --require-word，7 页，结构和实排均通过。覆盖保护、原件字节和暂存清理通过，见 .qa/dec22-p6-cli.log。人工核对范围为诊断表、验收日志和摘要，未逐页目视审阅，未对刷新稿运行 SDK。
- 发行包位于 dist/v0.8.0/，与正式检查产物 SHA-256 一致。
  - agentdocxkit-0.8.0-py3-none-any.whl `828f6f5e262be283ad0add939f07936ca31b11705e21115082a84107194c90d7`
  - agentdocxkit-0.8.0.tar.gz `6ca879aa7d24b02d515c0f16b31fe88b77efec29a6ae2d0c0f2471d093b80fd5`

## 独立条件任务

- [ ] **C.1 Git 迁移**。安排维护窗口后，将本地 SHA-1 工作树迁至远端 SHA-256。保留未提交文件、忽略文件和钩子，核对内容并验证正常 fetch、pull、push 后再停用发布副本。
- [ ] **C.2 云端实排**。确有云端严格验收需要且上轮 5.1 已完成时，部署专用 Windows 交互式 runner 和受保护的 word-release 环境，手动验证成功与失败路径。此前继续本地实排。
- [ ] **C.3 性能**。约定日常报告预算并稳定超预算后，用 scripts/benchmark_synthetic.py 和同机剖析定位图片 ID、样式查找成本。仅保留收益明确且不损害 ID 唯一性、关系、内存和小稿速度的优化。

## 验收与记录

上轮完整记录见 git show 5ecf753:TODO.md。上轮阶段 5 已提交 5ecf753，远端 5c6c9f9，Actions 51028708331 基础检查通过，推送未执行云端 Word。

基础检查运行 `uv run --locked --python 3.12 python scripts/check_release.py`。正式验收在正常完整性、可交互的 Windows 桌面环境追加 `--require-word`。低完整性环境跳过或拒绝运行不能记为实排通过。用打包示例覆盖 starter、single-report 和 course-report，正式交付走 build → refresh 到独立副本 → audit --source … --require-word。保留实际命令、版本、诊断、人工抽查范围与未验证项。
