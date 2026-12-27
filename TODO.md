# AgentDocxKit 待办

以下任务在满足各自条件时启动。日常检查和正式发布按 [README](README.md#开发与测试) 执行。

- [ ] **C.1 Git 迁移**。安排维护窗口后，将本地 SHA-1 工作树迁至远端 SHA-256。保留未提交文件、忽略文件和钩子，核对内容并验证正常 fetch、pull、push 后再停用发布副本。
- [ ] **C.2 云端实排**。确有云端严格验收需要且已落实环境保护时，部署专用 Windows 交互式 runner 和受保护的 word-release 环境，手动验证成功与失败路径。此前继续本地实排。
- [ ] **C.3 性能**。约定日常报告预算并稳定超预算后，用 scripts/benchmark_synthetic.py 和同机剖析定位图片 ID、样式查找成本。仅保留收益明确且不损害 ID 唯一性、关系、内存和小稿速度的优化。
- [ ] **C.4 CI 维护**。升级并固定支持 Node.js 24 的 setup-uv，复核 Windows 基础检查。

## 历史记录

- [外部封面设计与验证](docs/cover-docx-design.md)
- [0.9.3 Word 审查与修复记录](https://github.com/Kealvynn/AgentDocxKit/blob/v0.11.0/TODO.md)
- [0.10.0 架构重构与回归](docs/refactor-audit.md)
