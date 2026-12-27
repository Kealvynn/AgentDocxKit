# AgentDocxKit

Build editable Word documents from Markdown with native equations, numbered headings and lists, figures, tables, code listings, captions and updatable cross-references.

[Architecture](docs/architecture.md) · [External covers](skills/agentdocxkit/references/project.md#external-docx-cover) · [Reading audit results](skills/agentdocxkit/references/workflow.md#reading-json)

## Install and run

Use Python 3.12 or later. Run `uv tool install .` from the repository root for a standalone CLI or `uv build --wheel` for a local wheel. For the bundled Skill, follow the managed installation instructions below. Back up existing output before using `--force`.

```powershell
agentdocxkit check report.md
agentdocxkit build --force report.md -o draft.docx
agentdocxkit check report.md --profile layout.toml
agentdocxkit build --force report.md --profile layout.toml -o custom.docx
agentdocxkit audit custom.docx --source report.md --profile layout.toml --format json
agentdocxkit check report.toml --format json --show-profile
agentdocxkit build --force report.toml -o output.docx --format json
agentdocxkit refresh --force output.docx -o reviewed.docx
agentdocxkit audit reviewed.docx --source report.toml --require-word --format json
```

`check` validates the source and layout. Use `--show-profile` with JSON to inspect the resolved settings. `build` runs the same validation before writing a DOCX. `audit` checks sections, styles, fields, bookmarks, table grids, images and link relationships. Use `--word` or `--require-word` to measure actual pagination.

Add `--source` to detect content outside chapters and compare heading levels, paragraphs, lists, captions, equations, images, table cells, code and bibliography entries. Use the same `--profile` for all three commands. The build stores a layout fingerprint in the DOCX `identifier`. If it is missing or mismatched, verify the layout and rebuild. Final acceptance requires `--source` and `--require-word` and rejects missing image placeholders.

## Sources and layouts

Use local images. Explicit UNC and device paths are rejected. Verify linked files at the delivery location because offline builds allow missing hyperlink targets. On POSIX, publishing a new file without replacement needs hard-link support and preserves the private staging permissions. Check permissions before sharing.

Markdown holds content, structure and stable IDs. A project manifest specifies `schema_version = 1` and lists `sources` in reading order. Images and relative links resolve against the chapter that uses them. The CLI profile overrides the manifest profile, which overrides built-in defaults. In a layout TOML file, specify the schema version and only the settings you want to change.

The default uses A4 paper, normal margins, justified 12 pt SimSun text, 1.5 line spacing, a two-character first-line indent and no extra paragraph spacing. Level one starts on a new page in centered 16 pt type. Lower levels use left-aligned 14 pt and then 12 pt type. Numbering follows `一、`, `1`, `1.1` and `1.1.1`, restarting under each parent.

Body page numbers start at 1 and appear centered. Two spaces separate figure and table numbers from titles. The bibliography starts on a new page and appears in the table of contents (TOC). Two eligible top-level body headings trigger a two-level TOC.

- [Markdown syntax and references](skills/agentdocxkit/references/source-format.md)
- [Layout options](skills/agentdocxkit/references/layouts.md) and [pagination review](skills/agentdocxkit/references/troubleshooting.md#pagination-review)
- [Single report](skills/agentdocxkit/assets/single-report/report.md) and [continuous layout with five heading levels](skills/agentdocxkit/assets/single-report/layout.toml)
- [Multi-file report with a cover and TOC](skills/agentdocxkit/assets/course-report/report.toml) and [lab layout](skills/agentdocxkit/assets/course-report/layout.toml)
- [Starter](skills/agentdocxkit/assets/starter/), [project setup](skills/agentdocxkit/references/project.md) and [rebuilding delivered reports](skills/agentdocxkit/references/troubleshooting.md#rebuilding-delivered-reports)

Keep IDs stable when switching layouts. The generator updates captions, numbering and references. In desktop Word, press `Ctrl+A` and `F9` to update body fields. In Chinese Word, select `图`, `表` or `公式` for cross-references. Equation numbers also have visible bookmarks. For bibliography entries, choose the paragraph number under numbered items.

## Codex writing Skill

For a managed Windows installation, download a trusted release wheel and use uv and Python 3.12+ in a regular PowerShell session. Bootstrap with uvx once.

```powershell
$wheel = (Get-Item .\agentdocxkit-0.12.0-py3-none-any.whl).FullName
uvx --python 3.12 --from $wheel agentdocxkit manage apply $wheel
agentdocxkit manage status
```

Invoke `$agentdocxkit` in Codex. Keep the interpreter and uv tool directory. Run the following operations individually as needed. Installing by version requires GitHub CLI and published release assets. The manager verifies the GitHub SHA-256 digest.

```powershell
$manager = "$HOME\.agents\agentdocxkit\manage.py"
python $manager apply $wheel
python $manager apply 0.12.0
python $manager rollback
python $manager recover
```

When upgrading from 0.12.0, run the bootstrap command above with the **new** trusted wheel, including after a rollback to 0.12.0. The old helper cannot update itself. If interrupted while the helper is unavailable, use the same external wheel with `agentdocxkit manage recover`. Use an absolute path for `AGENTDOCXKIT_HOME` when overriding the default. The manager verifies local files against trusted state before switching. A cleanup warning after installation identifies retained files and leaves the committed version active.

Use a separate Python process so Windows can replace the launcher. The manager keeps state, its script, wheels and Skill backups in `~/.agents/agentdocxkit`. It retains the previous environment and launcher alongside their original locations for offline rollback. After an interrupted switch, close processes holding files, run `recover` and check `status`.

Only managed versions support upgrades and rollback. Before switching, back up any existing Skill outside the discovery path. For a standalone CLI, verify its origin, back it up and run `uv tool uninstall agentdocxkit` before installing the managed pair. Avoid mixing installations. Save local changes in your project, restore original files and retry. Keep generated files outside the Skill directory.

## Development and testing

This repository uses Git’s SHA-256 object format. Run `git rev-parse --show-object-format` to confirm that your clone reports `sha256`.

Run `uv sync --locked` from the repository root. Local development and CI share [one check script](scripts/check_release.py). CI uses uv 0.13.7 and Python 3.12. For restricted workspaces see [pre-commit checks](#pre-commit-checks).

| Stage | Command | Coverage |
| --- | --- | --- |
| Development | `uv run --locked --python 3.12 python scripts/check_release.py --quick` | Unit tests |
| Push or PR | `uv run --locked --python 3.12 python scripts/check_release.py` | Static checks, tests, packaging, isolated installation and examples |
| Candidate | `uv run --locked --python 3.12 python scripts/check_release.py --require-word` | Base checks and desktop Word |
| Release | `uv run --locked --python 3.12 python scripts/check_release.py --release` | Candidate checks, clean tag, provenance and artifact retention |

The last three modes accept `--openxml-sdk "$env:OPENXML_SDK_DLL"`. Desktop Word needs an interactive Windows session. For one module run `uv run --locked python -m unittest discover -s tests -p test_workflow.py`. Keep temporary records in `.qa/`.

### Regression scope

Keep the generator, Skill, public examples, minimal regressions and synthetic benchmarks here. Keep private reports, datasets, delivery history, approved expectations and logs in their own projects. Use the installed CLI and JSON for external regressions. Reproduce failures here with sanitized examples, then verify the fix in the original project. A test that detects a page limit violation passes even though the report fails delivery.

### Synthetic benchmarks

Run `uv run --locked python scripts/benchmark_synthetic.py` for three runs each at 10, 100 and 500 sections or add `--sizes 100 500 2000 --repeat 5`. Each section includes a heading, text, reference, list, table and equation. The same small image appears in the first ten sections or every section. The cases coincide at ten sections. CSV reports median wall time including startup in seconds and maximum peak working set in MiB for check, build and source audit. Temporary samples are removed automatically.

Compare serial runs on the same machine. Measure real delivery separately. This benchmark excludes text-only workloads, decoding distinct large images and Word pagination.

### Preparation and diagnostics

See [architecture](docs/architecture.md) for parsing, resource reuse and independent inspection. Use uppercase snake case for diagnostic constants. Add each code once to the [diagnostic table](skills/agentdocxkit/references/troubleshooting.md#common-diagnostics). Release checks compare Python and Word script codes against source and packaged tables. Review meanings manually.

### Release checks

1. Verify the lockfile, Ruff, formatting, mypy and local links. Unit coverage measures package lines and branches in the main process without a percentage gate. It excludes subprocesses and Word tests.
2. Build the source distribution, a wheel from it and a wheel directly from the working tree. Check versions, Python requirements, dependencies, license, attribution and repository URL.
3. Compare tracked Skill bytes across archives, isolated installation and managed Windows deployment. Check Markdown links, images and diagnostics in an isolated Skill copy.
4. Install locked runtime dependencies and the release wheel in a temporary environment. Check the CLI, default layout and Word scripts. Windows also tests upgrades, local modifications, locking, offline rollback and reinstallation using temporary versions.
5. Run `check`, `build` and `audit --source` on the starter, single report and both multi-file examples. Write output outside the Skill.

Strict mode uses the installed wheel for desktop Word tests. Empty, skipped or failed suites block acceptance. An independent unsaved document must stay accessible and intact. Require exit code 0 and both base and Word checks to pass. Investigate page changes against fonts and layout. Keep Python and PowerShell protocol components together. Never publish a refreshed copy after a protocol failure.

[GitHub Actions](.github/workflows/release-checks.yml) runs base checks on pushes and pull requests. A manual default-branch run with `require_word` uses one wheel for both stages in the protected `word-release` environment. Other branches cannot request this job. Restrict the environment to the default branch, require approval and use a dedicated isolated interactive Windows runner labeled `desktop-word`. Keep personal workstations off public runner pools. Without a suitable runner, run strict checks locally on trusted Windows and record the commit and results. Queued or skipped jobs do not count.

### Pre-commit checks

Run once per clone. In restricted workspaces keep the same external environment path in subsequent terminals.

```powershell
# Uncomment only if the in-project environment is restricted
# $env:UV_PROJECT_ENVIRONMENT = Join-Path $env:LOCALAPPDATA 'AgentDocxKit\dev-venv'
uv sync --locked
uv run --locked pre-commit install
uv run --locked pre-commit run --all-files
```

Hooks run safe Ruff fixes and formatting on staged Python files. Run `uv sync --locked` after lockfile changes. If a hook edits files, review `git diff`, stage selectively with `git add -p` and retry. Resolve other errors manually. Run `uv run --locked mypy` for the full package. For read-only checks run `uv run --locked ruff check .` and `uv run --locked ruff format --check .`.

### Word round trips

Use a regular Windows session with desktop Word. Low-integrity workspaces may restrict the local environment. See [restricted Windows workspaces](skills/agentdocxkit/references/troubleshooting.md#restricted-windows-workspaces). The first command tests round trips, length limits, adjacent tables and code boxes, and timeout cleanup without the independent instance check. The second uses Open XML SDK 2.x in Office 2013 mode. Point the variable to DocumentFormat.OpenXml.dll.

~~~powershell
uv run --locked python tests/integration/word_roundtrip.py
./tests/integration/validate_openxml.ps1 -Sdk $env:OPENXML_SDK_DLL -Documents ./output.docx
~~~

The SDK option validates all four built examples. Omitting it records a skip. Loading or validation failures block checks when supplied. Strict mode first tests PowerShell failure propagation with exit code 1. Record SDK results separately before and after refresh. Some Word versions add settings such as `useWord2013TrackBottomHyphenation` that older SDKs reject. Keep raw output and inspect the affected parts and nodes.

### Provenance and permissions

Development checks allow local edits. Run `--release` only on a clean trusted checkout tagged `v` plus the source version. It requires Word and checks HEAD and working tree before and after testing. Save the full log and verify version, Git object format, commit, tag, tree status, lockfile digest, Hatchling version and both artifact hashes.

After acceptance the script verifies staged hashes and saves the wheel and source archive together under `dist/v<version>`. An existing directory must contain exactly the matching pair. Links, extra or missing files and digest mismatches stop the process without replacing it. Ship the verified wheel. Compare hashes after any rebuild. Release checks use `uv build --no-build-isolation` in the locked environment. Ordinary isolated builds may resolve a different backend.

When upgrading actions/checkout or astral-sh/setup-uv, check upstream tags with `git ls-remote https://github.com/OWNER/REPO.git refs/tags/v6`, review changes and pin full commits in both jobs. Keep `contents: read` and `persist-credentials: false`. Run external PRs on hosted runners without secrets. Review workflows and build scripts before approval. Restrict desktop runner groups to trusted default-branch workflows and review contributors, approvals, credentials and session isolation. Otherwise keep Word checks local.
