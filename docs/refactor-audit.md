# AgentDocxKit refactoring audit

The audit began at `c236007` on local `master` (0.9.3). Version `0.10.0.dev0` distinguished the development build from the previous local installation. See [architecture](architecture.md) for current responsibilities.

## Scope and method

The baseline contained 91 Git-tracked files. We reviewed Python imports, Markdown and TOML inputs, the Word script protocol, tests, packaging, CI, installation scripts, Skill and examples. Runtime checks focused on references, covers, pagination, file preservation after errors and distribution integrity. We checked dependency consistency against the lockfile and tested sample images and covers through generation and output inspection. Private DOCX files in the repository root were excluded.

## Findings and fixes

| Priority | Baseline evidence and impact | Fix and verification |
| --- | --- | --- |
| High | `check_release.main` copied two packages sequentially. A conflict on the second could leave a partial release | Recheck both against original digests in a temporary directory and retain together. Test conflicts, changed content, repeat runs and Word failures |
| High | `validate.validate` created a ReadyDocument with an empty fingerprint before evaluating diagnostics. Existing callers guarded against misuse | Separate analysis from writable output. A missing reference prevents construction and preserves existing files |
| Medium | Frozen `Semantics` exposed writable dictionaries and lists shared by rendering and audit | Use read-only mappings, tuples and named equation requests. Verify immutable targets and rejection of references redirected to another valid figure |
| Medium | `audit` imported the writer through `pipeline` and `audit_fields` used rendering's TOC instructions | Isolate preparation, share OOXML rules and test dependency direction |
| Medium | `audit_layout` combined OOXML, Word invocation and acceptance. PowerShell held scattered length rules | Separate static reading, desktop execution, protocol decoding and evaluation. Test Python page limits and missing or invalid evidence |
| Medium | `cli.main` converted unexpected errors only in JSON mode and inferred text structure results from all diagnostics | Share operation results and report structure and layout independently. Test strict skips and internal errors |
| Medium | Strict CI repeated the entire base job | Make jobs mutually exclusive. Manual default-branch Word verification builds once under protection. External contributions use hosted base checks only |
| Medium | `Run.add_picture` scanned every existing story ID per image. Profiling 300 images attributed 1.385 seconds cumulatively to `next_id` | Read the maximum at the first body or front image, then increment per render. Avoid cover collisions separately. Check IDs, relationships and repeated image payloads |
| Low | Invalid input matrices launched many CLI processes | Keep process boundary tests for four commands and reuse the interpreter for argument matrices. Preserve JSON, exit code and stderr assertions |

## Design decisions

Public examples and independent checks justified retaining single and multi-file sources, both cover types, TOC, native math, figures, tables, code, bibliography and updatable references. Keeping the four commands and JSON version spared scripts a migration. We removed obsolete internal module paths and duplicate CI dependencies.

We retained atomic writes, read-only audits, separate refreshed copies, isolated package checks and protection for independent Word sessions. Fixed page counts served as regression signals in known environments. Projects retained their own delivery criteria. Performance-sensitive paths avoided global cross-document caches.

## Verification record

The baseline and candidate ran on the same Windows machine with Python 3.12.16, uv 0.13.7, Hatchling 1.33.0 and desktop Word 16.0.17932. Dependencies and lockfile were unchanged. The uncommitted candidate was ineligible for tagging or publication as v0.9.3.

| Measure | Baseline | Development |
| --- | --- | --- |
| Python package files including initializers | 32 | 48 including 7 new subpackage initializers |
| Direct project imports in audit.py | 13 | 8 |
| Unit tests with coverage in a regular Windows session | 183, 1 skipped, 34.643 s | 191, 1 skipped, 31.146 s |
| Total reported coverage | 91% | 92% |
| Covered branches | 1794 / 2082 | 1814 / 2098 |
| Desktop Word integration | 14 / 14 in 174.360 s | 14 / 14 in 161.566 s |
| Builds in manual strict default-branch CI by job analysis | 2 | 1 |

In a restricted session `scripts/check_release.py --quick` passed all 191 tests including the low-integrity case skipped in regular sessions. Coverage measured the main test process only. Moving subprocess tests in-process contributed to the reported increase.

Splitting modules increased file count. AST analysis including type references and package initializers counted 129 direct import edges before and 157 after. The main benefit was clearer dependency direction and responsibility. The old audit entry loaded rendering indirectly. Audit and rendering now import independently with no static cycles found. Local `.qa/rework093/inventory.md` records dependencies, callers and baseline file destinations.

### Output and release verification

We generated four public examples in isolated directories. Source audit evidence and SHA-256 digests for all `word/` parts matched across versions. Audit preserved file hashes. Isolated installation used the wheel and 21 Skill files extracted from the source distribution.

The initial Office DLL 2.5.4728.0 could not construct an Office 2013 validator. Open XML SDK 2.9.1 on the same machine reported zero errors for all four packaged example builds. This covered only unrefreshed builds. The script gained an Office 2013 support check.

The complete candidate rerun with `uv run --locked --python 3.12 python scripts/check_release.py --require-word --openxml-sdk "$env:OPENXML_SDK_DLL"` exited 0 in 207.28 seconds. Ruff, formatting, mypy, isolated installation, four examples, Word failure propagation, 14 live round trips, cross-reference selection lists and protection of an independent unsaved document passed. Formal release retention was unused.

Local records in `.qa/rework093/` include `before.log` for baseline, `quick.log` for restricted checks and `final.log` for package and Word results. Wheel SHA-256 was `bb5fc65c485cbcfc3c756bd602cc952154d4df646336255b4f17c58e8da777c0` and source archive SHA-256 was `4466fb25e7f25a72ca16e40a6dacdc458b1d9414e02dab8f27c82373b15c5ab8`. Release required verification of the final commit.

Desktop Word opened both course examples read-only, updated fields and TOCs in memory, repaginated and exported PDFs. Each had 7 pages with body starting on page 4. Review covered both covers, abstract, TOC, figures, tables, equations, code and bibliography. Pages 2–7 matched page by page at 640 pixels on the long edge. Poppler warned about missing display fonts for Symbol and ArialUnicode. Spot checks found no obvious missing glyphs or displacement. Other font environments need separate pagination tests.

Local YAML parsing and 12 event, input and branch combinations verified CI conditions. Simulated Word failure, changed inputs and artifact conflicts prevented retention. Tag and cleanliness checks rejected the actual working tree as expected. No tag, remote CI run, runner deployment or publication occurred.

### Same-machine synthetic benchmarks

Default `scripts/benchmark_synthetic.py` settings ran each case three times. Times are median seconds including startup. Peak memory is the largest build working set in MiB. Images count insertions of one small image.

| Sections / images | Check before → after | Build before → after | Audit before → after | Build peak before → after |
| --- | --- | --- | --- | --- |
| 10 / 10 | 0.295 → 0.321 | 0.448 → 0.434 | 0.356 → 0.346 | 41.0 → 41.4 |
| 100 / 10 | 0.354 → 0.347 | 1.230 → 1.229 | 0.502 → 0.494 | 57.5 → 57.5 |
| 100 / 100 | 0.375 → 0.378 | 1.485 → 1.417 | 0.555 → 0.543 | 59.7 → 59.8 |
| 500 / 10 | 0.584 → 0.582 | 5.418 → 5.227 | 1.379 → 1.314 | 139.6 → 139.7 |
| 500 / 500 | 0.725 → 0.722 | 11.136 → 6.258 | 1.687 → 1.751 | 151.2 → 150.9 |

Build time fell 43.8% for 500 sections and 500 images. Audit took 0.064 seconds longer in that case and validation took 0.026 seconds longer for the small sample. Startup was included and background tasks were uncontrolled. Results cannot establish universal speedups. Tests excluded many distinct large images, other Word versions and external projects.

## Maintenance considerations

Image writing retained python-docx relationship management and directly used its lower-level inline image API. Review ID allocation and cover merging when changing dependencies or adding drawing paths. Word scripts retained rules requiring live positions and ranges. Preserve measured evidence before migrating them. Git object format, global installation and existing user documents remained unchanged.

## Second independent review

The first round was committed as `dfff83a`. Package sources from `c236007` and `dfff83a` ran identical temporary examples in separate Python processes for comparison with the fixes. The following results distinguish pre-existing issues from gaps in the new workflow. Earlier benchmarks and checks remain the first-round record.

### Three-version comparison

| Case | Baseline and first commit | Second review |
| --- | --- | --- |
| A PNG with a .docx extension was also the forced output path | Both replaced the image with a ZIP | Record resolved paths and protect logos and body images before writing. Return OUTPUT_INPUT_CONFLICT and preserve bytes |
| Text-bearing block content controls, revision containers or special symbols in paragraphs | Both passed source comparison | Return DOCX_SOURCE_UNSUPPORTED_CONTENT for unverifiable body content. Retain separate cover checks and valid nonbreaking hyphens |
| Missing body, malformed style types or Boolean attributes | Both Python APIs raised exceptions | Return DOCX_READ_FAILED and stop pagination. Keep separate INTERNAL_ERROR tests for auditor failures |
| Escaped CRLF in TOML metadata | Both added line breaks and rejected their own output | Normalize line endings when parsing. Titles and subtitles pass post-build audit |
| Import rendering or inspection independently | Both loaded the source parser | ReadyDocument describes input only. Imports avoid parsing and preparation workflows. Static dependency tests prevent regressions |

### Review and corrections to the first commit

- When reusing a release directory, `retain_verified` accepted a third package or a candidate modified after checking. We reproduced both scenarios with two temporary files against the original and fixed implementations. Both now stop while preserving existing files. Strict Word checks also reject empty and skipped suites.
- Word TOC checks could pass if measured headings and TOC entries omitted the same item. Compare counts across source, eligible Word headings and actual TOC entries before checking titles and pages. Derive caption counts independently from source. Internal protocol v3 removed total page limits unused by PowerShell and validates physical pages in diagnostics. CLI JSON stayed unchanged.
- Reordering tests exposed lost empty Git configuration values when the Windows search path test reset the whole environment. Restoring only PATH allowed Word operation tests to run before installation tests.
- Cover logos and body images share inline writing and alt text handling. Drawing IDs and resource caches remain per document. Preserve ordered link occurrences alongside the target index because repeated links need counts and ordering.

### Second-round results

| Check | Local result |
| --- | --- |
| Quick tests | All 196 passed in restricted Windows. Targeted reruns with Word operations before release checks also passed |
| Full checks | Ruff, formatting and mypy passed for 48 source files. A regular session ran 196 tests and skipped only the restricted case covered above. Main process coverage was 92% with 1829/2108 branches |
| Distribution | Isolated wheel installation and verification of 21 Skill files in the source archive. Open XML SDK 2.9.1 in Office 2013 mode reported zero errors on four builds |
| Output consistency | Combined digest of four examples' word/ parts and source audit evidence remained `881430250806cd54d6860b92d4662d0ad8a147c649a8cc6bb5cd2b7de729fe02` |
| Desktop Word | Strict checks exited 0. All 15 round trips passed in 177.601 seconds, including front headings, repeated images and caption placement together. Failure propagation, cross-reference lists and an independent unsaved document passed |
| Large-document smoke test | Check, build and source audit passed for 500 sections with 10 and 500 image insertions. Each ran once alongside Word tests, precluding performance comparisons |

Full checks used `--require-word --openxml-sdk` on the local development tree. No release tag, distribution, global Skill change or remote CI run occurred.
