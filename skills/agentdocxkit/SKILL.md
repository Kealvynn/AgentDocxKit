---
name: agentdocxkit
description: Generate editable Word DOCX reports from single or multi-file Markdown sources. Use for custom TOML layouts, figures, tables, equations, updatable tables of contents and cross-references, rebuilding, auditing and delivering reports.
---

# From source to Word

Confirm deliverables, formatting requirements and available materials. Check `agentdocxkit --version`. Resolve links relative to this Skill and run commands in the user's project.

| Task | Starting point |
| --- | --- |
| Existing Markdown | Check the original and fix unsupported [syntax](references/source-format.md). Reuse the manifest if present. |
| New report | Copy the [starter](assets/starter/) into a new directory. Replace `【待填` markers and follow [project setup](references/project.md) for chapters, covers and checks. |
| Formatting requirements | Consult [layouts](references/layouts.md), override only required fields and verify with `check --show-profile --format json`. |
| Figures, tables, equations, code and citations | Copy target blocks and references from the [single report](assets/single-report/report.md). Replace data, IDs and sources. |
| Institutional cover | Complete a one-page DOCX. See the [manifest](assets/course-report/external.toml) and [supported features](references/project.md#external-docx-cover). After edits, rebuild, refresh, run strict checks and compare the first page. |
| Abstract, lab numbering, appendices or body pagination | Use the [multi-file report](assets/course-report/report.toml) and [lab layout](assets/course-report/layout.toml). Page limits apply only to this example. |
| Rebuild, pagination drift or unavailable Word | Use [troubleshooting](references/troubleshooting.md) to distinguish manual edits, source changes and layout differences. |

## Workflow

1. Put content and stable IDs in Markdown, source order and acceptance criteria in `report.toml` and appearance in `layout.toml`. Single files can use Markdown directly.
2. Run `agentdocxkit check report.toml` while writing. Check the entire manifest to resolve cross-chapter references.
3. Follow [build and acceptance](references/workflow.md). Run `build`, `refresh` and `audit --source … --require-word` in order. Rebuild a fresh copy after edits. Report files, structural findings, Word results and open items. If Word did not run, state that pagination remains unverified.

Requires Python 3.12+ and AgentDocxKit 0.11.0+. If only the Skill is available, run `uv tool install .` from the local source root or install a local wheel. Refresh and pagination require desktop Word on Windows.
