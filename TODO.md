# AgentDocxKit backlog

Start each task when its prerequisites are met. Follow the [README](README.md#development-and-testing) for routine checks and releases.

- [ ] **C.1 Git migration** — Schedule a maintenance window to migrate the local SHA-1 working tree to remote SHA-256. Preserve local changes, ignored files and hooks. Verify content and fetch, pull and push before retiring the publishing checkout.
- [ ] **C.2 Hosted Word checks** — When hosted verification is needed and protections are in place, provision a dedicated interactive Windows runner and protected `word-release` environment. Test success and failure manually. Continue local checks until then.
- [ ] **C.3 Performance** — Agree on a budget for typical reports. If workloads consistently exceed it, use `scripts/benchmark_synthetic.py` and same-machine profiling to measure image ID and style lookup costs. Require measurable gains without compromising ID uniqueness, relationships, memory use or small-document speed.
- [ ] **C.4 CI maintenance** — Upgrade and pin setup-uv with Node.js 24 support and recheck Windows base checks.

## History

- [External cover design and verification](docs/cover-docx-design.md)
- [0.9.3 Word audit and fixes](https://github.com/Kealvynn/AgentDocxKit/blob/v0.11.0/TODO.md)
- [0.10.0 architecture and regression checks](docs/refactor-audit.md)
