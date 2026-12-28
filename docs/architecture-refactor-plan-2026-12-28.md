# AgentDocxKit architecture review and refactoring plan

**Status** — Implemented. See the acceptance record below. Baseline verification used Windows, Python 3.12.16 and local commit `b3c1f1f644f18bd9a643a9e5b4aa11684b92b6e6e8dd593b5ca1166538a99087`. Finding IDs refer to the supplied `architecture-audit-2026-12-28.md`. The review changed no implementation files.

**First decision** — Fix a reproducible failure in external cover inspection before moving any boundaries. Then simplify how inspection identifies the report, compares chapters and attributes errors. Retain the current package structure, standalone manager, one wheel, independent DOCX reader and desktop Word adapter. Preserve valid input, generated output, public JSON, CLI syntax and installation state. Record the specific diagnostic corrections separately from behavior-preserving changes.

## Independent verification

### A build that fails its own source audit

The boundary risk in ARCH-03 has a concrete failure mode. A minimal project with a one-paragraph external cover and one Markdown chapter passes both `check` and `build`. Put a matched `w:bookmarkStart` and `w:bookmarkEnd` directly under `w:body`, immediately before and after the cover paragraph. Run `audit draft.docx --source report.toml` on the untouched draft.

| Cover input | Check / build | Source audit |
| --- | --- | --- |
| No bookmark | 0 / 0 | 0 |
| Pair inside the paragraph enclosing its run | 0 / 0 | 0 |
| Pair around the paragraph | 0 / 0 | 1, `DOCX_READ_FAILED`, undefined namespace prefix |

[Cover comparison](../src/agentdocxkit/inspection/cover.py) passes individual body children to [inspect_cover_story](../src/agentdocxkit/ooxml/cover.py) at line 136. Preflight passes the whole part. Generic lxml children lack the namespace mapping supplied by python-docx wrappers for `root.xpath(".//w:r/w:tab")`. The exception arises before the cover count is returned. Changing the count alone cannot fix it. A process-local experiment using `root.find(".//" + qn("w:r") + "/" + qn("w:tab")) is not None` made all three cases pass. No patch was persisted.

An extra text-bearing `w:sdt` inserted into the external sample immediately **before** the section break produced the same read error. **After** the break it correctly produced `DOCX_SOURCE_UNSUPPORTED_CONTENT` (exit 2). The cover side must still reject unsupported objects after the fix.

### Findings and decisions

| ID | Evidence and qualification | Decision |
| --- | --- | --- |
| ARCH-01 | Quote precedence repeats in style selection, expected content and numbering. Validation collects targets and resources. It has no equivalent paragraph-style branch. Caption settings and target metadata are already shared. `walk_blocks` loses item boundaries, exact quote depth and next-block context. | Share the source role rule. Keep list labels, break handling, caption placement in the writer and actual XML interpretation independent. |
| ARCH-02 | Ruff 0.17.7 C901 above 10 found **35** occurrences in `src`, **37** including the release script, **38** including the experimental cover probe. Nested functions count separately. Highest values include `parse_response` 29, `_cmd` 28, `_Builder.block` 24 and `load_profile` 20. | Split around distinct responsibilities and testable invariants. Avoid a repository-wide complexity target or one helper per branch. |
| ARCH-03 | `compare_cover` returns a count including the break, or zero on failure. The caller subtracts one for evidence. Both object counting and unsupported-content checks recover the XML boundary from paragraph/table indexes. | Correct the query first. Return the validated boundary directly and derive both views once. |
| ARCH-04 | The link callback receives only a URL and closes over per-chapter position state. Four consecutive inputs produced rejected-link lines 4, none, 1 and 3. No leak reproduced. Numeric format, pattern and suffix were ignored for none/decimal and rejected for custom, as [documented](../skills/agentdocxkit/references/layouts.md). | Make state ownership explicit. Keep parser construction local. Preserve the existing profile and manifest validators where they already use field metadata or key sets. |
| ARCH-05 | Injecting `TypeError` into cover `_inspect` yielded `COVER_DOCX_READ_FAILED` (2). Injecting `RuntimeError` into `pipeline.render` yielded `OUTPUT_FAILED` (1). Both are fault injections. The bookmark case above is a real input. | Separate library decoding, expected import failures and programmer errors. Preserve lazy parsing and atomic publication safeguards. |
| ARCH-06 | [source_at](../src/agentdocxkit/inspection/fields.py) at line 173 ran **zero times** across four passing source audits under a Python call profiler. Its scan scales with diagnostic lookups × bookmarks. Completed bookmarks are recorded in end order. Nested ranges defeat a simple nearest-start lookup. | Defer indexing. Benchmark malformed documents separately if diagnostic latency becomes material. Keep installation verification at every state transition. |
| ARCH-07 | Calling `configure_document` twice raises a duplicate `ADK Code Table` error. The renderer configures a fresh document once. The outer `manage` entry advertises help, while the standalone parser owns actions. | Consolidate title cleanup. Defer repeated configuration support and retain help routing. Keep archive checks independent. |

**Additional protocol evidence.** Using the [audit fixture](../tests/test_word_protocol.py), a failed response containing a `WORD_PARAGRAPH_LINES` issue accepted string values for `actual` or `display_page`. String `end_page` and `object_page` were rejected. Both latter keys are missing from `WordIssue`. The [desktop producer](../src/agentdocxkit/word/desktop.ps1) also emits `section`, `footer_type`, `excerpt`, `level`, `words` and `paragraphs`. This is incomplete validation of optional data. It does not demonstrate a successful refresh of an invalid document.

### Measurements

- Ruff check and format passed (93 files formatted consistently). Mypy passed on 49 files. The parent coverage process ran **216 tests, all passed**. Coverage 7.18.0 measured 5,044/5,460 statements (92.38%), 1,957/2,304 branches (84.94%) and 90.17% combined. The audit's 1,867/2,228 matches the previous baseline recorded in `refactor-plan-2026-12-27.md`. Manager coverage was 66.54% combined. Subprocess execution is outside this measurement.
- A name-based AST scan found no unmatched names among 347 top-level production functions, classes and uppercase assignments using loads, attributes and imports in source and tests. Name collisions and indirect use limit this heuristic. No deletion is justified by this scan.
- All four source CLI checks, builds and source audits passed. Two fresh builds per fixture had byte-identical uncompressed `word/` members within each pair. Counts below are for drafts. No desktop Word, SDK, deployment or release run was performed for this review.

| Skill fixture | Matched / expected chapters | REF | SEQ | TOC | External cover blocks |
| --- | ---: | ---: | ---: | ---: | ---: |
| starter/report.toml | 1/1 | 0 | 0 | 0 | — |
| single-report/report.md with its layout.toml | 1/1 | 8 | 4 | 0 | — |
| course-report/report.toml | 4/4 | 7 | 5 | 1 | — |
| course-report/external.toml | 4/4 | 7 | 5 | 1 | 3 |

The [synthetic benchmark](../scripts/benchmark_synthetic.py) used three fresh processes per command. Local medians include startup. The final column is the largest peak across commands.

| Sections / images | Check (s) | Build (s) | Source audit (s) | Peak MiB |
| --- | ---: | ---: | ---: | ---: |
| 10 / 10 | 0.302 | 0.426 | 0.340 | 42.0 |
| 100 / 10 | 0.340 | 1.252 | 0.517 | 61.3 |
| 100 / 100 | 0.369 | 1.406 | 0.567 | 63.6 |

Five batches of 500 tiny chapters gave a median 46.5 ms per batch. Constructing 500 CommonMark parsers with tables enabled separately took 22.7 ms. The latter omits custom rules. The synthetic benchmark uses one Markdown file per report and cannot establish a benefit from caching across chapters, cover parts or deployments.

## Delivery order

Each numbered change should stand alone with its tests. Keep diagnostic changes in separate commits. Stop on an unexplained change to evidence or output and isolate the responsible commit before continuing.

### P0 — Freeze the comparison and repair the cover query

1. Before editing, rerun the four fixtures using [check_samples](../scripts/check_release.py) as the argument reference. Store audit JSON and per-member digests under an ignored local QA directory. Normalize only workspace paths. Compare diagnostics, chapter counts, fields, sequences, objects, styles, sections and fingerprints. Avoid committing generated binaries.
2. Add the three bookmark cases to [cover audit tests](../tests/test_audit_cover.py). Change only the tab lookup to use qualified element names. Preserve the run-child constraint. Verify both sides of the section break with the content control mutation, actual tabs with nonstandard tab stops, and malformed bookmark pairs. Reject unsupported cover content with `COVER_DOCX_UNSUPPORTED`. Do not filter out generic children to avoid the exception.

**Exit** — All three intact drafts pass. The bookmark case reports one checked cover block. Invalid variants retain actionable diagnostics. Existing draft XML remains identical.

### P1 — Make report boundaries and expected roles explicit

1. In [inspection](../src/agentdocxkit/inspection/document.py), distinguish no external comparison, verified cover and failed cover. Have `compare_cover` return the verified break element and checked count excluding the break on success. Build one read-only report view from the direct children after that node. Keep all report roots for object and unsupported-content scans, and direct paragraphs/tables for chapter ranges. Leave the story position map and body-start bookmark intact. The first report root can belong to front matter.
2. Preserve whole-body counts without source and on failed cover comparison. Report zero checked cover blocks on failure and suppress ambiguous residual checks. Generated covers stay in normal title comparison. Test changed covers, missing boundaries, header inheritance, extra content, table-only chapters and missing TOCs.
3. In [style names](../src/agentdocxkit/ooxml/style_names.py), define quote over list over plain once. Map expected roles to writer styles separately. Use item depth for the first list label, including synthetic labels. Keep actual style-ID lookup independent. Consolidate Title/Subtitle template property removal in [styles](../src/agentdocxkit/ooxml/styles.py) without altering unrelated properties.

**Exit** — No count-to-boundary reconstruction. Independently assert literal styles and numbering for nested quotes, list continuations and non-paragraph item starts. Mutating only the DOCX role, caption order or sequence must still fail. Verify above/below captions and code pagination.

### P2 — Shorten inspection paths without changing their findings

1. In [content](../src/agentdocxkit/inspection/content.py), separate generated title/TOC coverage, single-chapter comparison, order/overlap and residual checks. Keep one owner for the covered indexes and failed-source set. Preserve first differences, diagnostic order, matched counts and table-inclusive ranges. Keep OMML normalization separate from rendering.
2. In [fields](../src/agentdocxkit/inspection/fields.py), separate per-story extraction from cross-story aggregation and body field classification. Reuse `StoryIndex`. Avoid retaining header/footer node maps after aggregation. Preserve image decode reuse, case-folded bookmark uniqueness, nested TOC ranges, ordered links and source locations.

**Exit** — Compare positive and mutated documents using existing audit, source-agreement and contract tests. Include overlapping marks, missing/reordered chapters, duplicated header names, changed REF targets and native versus field hyperlinks. Compare before/after C901 for touched functions and review any increase in state passed between helpers.

### P3 — Clarify input ownership and failure handling

1. Split [Word response validation](../src/agentdocxkit/word/protocol.py) by envelope, refresh and audit. Reuse the existing exact-type checker. Complete optional issue types and validate producer-supplied numeric fields when present. Keep display numbers separate from physical page bounds. Test booleans in numeric fields, warning-only results, invalid ranges, status disagreement and preservation of a previous refresh destination. Keep protocol v3 for unchanged payloads.
2. Group link position, inline line and rejected destinations in a chapter-local context in [parser](../src/agentdocxkit/source/parser.py). Keep the URL-only callback bound to that context. Test consecutive chapters, reference definitions, multiline text, captions, tables and silent parsing. Preserve line numbers, rejection order and custom heading rules.
3. Narrow exception conversion at the owning read/import/write sites, one boundary at a time. Cover corrupt ZIP/XML, missing relationships, lazy property parsing, disk failure and late cover import. Preserve the existing [late import test](../tests/test_cover_docx.py) expecting `OUTPUT_FAILED`. Unexpected faults in internal helpers must reach the CLI's `INTERNAL_ERROR` handler. Verify exit status, original file bytes and temporary-file cleanup. Avoid globally dropping exception classes.

**Exit** — Valid protocol fixtures and source diagnostics remain stable. Document each intentional rejection or error-code change with a failing-before, passing-after test.

### P4 — Verify the candidate and document ownership

Use the existing [release checker](../scripts/check_release.py). Run focused tests per commit and quick discovery at stage boundaries. The final command includes base checks, so a duplicate base-only run is unnecessary.

```powershell
uv run --locked --python 3.12 python scripts/check_release.py --quick
uv run --locked --python 3.12 python scripts/benchmark_synthetic.py --sizes 10 100 --repeat 3
uv run --locked --python 3.12 python scripts/check_release.py --require-word --openxml-sdk "$env:OPENXML_SDK_DLL"
```

Set the SDK variable to a verified local DLL before the last command. Quick mode runs only unit tests. Require lock, lint, formatting, typing, links, coverage review, both package paths, isolated CLI/Skill installation, managed upgrade and rollback, four draft SDK validations and desktop Word integration. Record skips with reasons. A missing Word or SDK run leaves candidate acceptance incomplete.

Compare P0 draft evidence and XML, then refresh and source-audit the bookmark reproduction with desktop Word. Check page starts, preserved cover content and absence of spurious read failures. Word rewrites XML, so compare refreshed evidence separately. Record SDK version and keep any post-save control diagnostic separate from draft results. Update [architecture](architecture.md) and the acceptance record. No tag, release, push or global install belongs to this plan.

## Work deliberately excluded

- Keep the exact cover geometry comparison separate from the one-twip body tolerance. Style inheritance also differs in cycle handling, fallback and representation. Keep the overlapping object sets distinct because presence and unsupported-content checks answer different questions.
- Defer a generic style schema, universal block visitor, parser singleton, broad math dispatch rewrite and speculative renderer or manager decomposition. Revisit a specific hotspot when a regression or repeated edit identifies a concrete boundary.
- The wheel helper, deployed helper and installed package helper are distinct files. Preserve independent hashes, pre-switch rechecks, recovery and post-install verification. Keep the manager runnable outside the package.
- The three ID scans, repeated cover style maps and import preflight are real work. Require a representative multi-part cover benchmark before combining them. Preserve per-kind maxima and avoid reusing mutable XML. For any performance change, compare repeated baseline and candidate runs on the same machine, verify the affected path actually ran and discard gains within observed run-to-run variation.


## Acceptance record

The candidate used Python 3.12.16 on Windows. The implementation ended at `68e938c`. This is a local candidate check with pending documentation, without a release tag or global installation.

| Stage | Change | Evidence |
| --- | --- | --- |
| P0 | `d8fecd9` qualified the run-child tab query | The paragraph-level bookmark test reproduced the original read failure. All three positions now pass with one checked block. Content controls before and after the break report the cover and source diagnostics respectively. |
| P1 | `369dfed` introduced the verified report view and expected role rule | Nested quotes, synthetic list labels and list continuations have independent literal style and numbering assertions. A changed continuation style fails source audit. |
| P2 | `bc6d0ce` separated TOC entries, chapter comparisons, ordering, residuals, story extraction and field classification | Overlapping and missing chapters, table-only content, nested TOC ranges and altered links remain covered. A header bookmark differing from a body name only by case is rejected. |
| P3 | `48a9853` checked protocol metadata, `158c15e` isolated link state and `68e938c` narrowed error handling | The new metadata test exposed 41 previously accepted invalid cases. Physical ranges reject reversed bounds. Display page 42 is valid on physical page 1. Four consecutive source parses retained lines 4, none, 1 and 3. |

Malformed XML and a missing styles part produce `COVER_DOCX_READ_FAILED`. Injected inspection TypeError and renderer RuntimeError or ValueError now reach `INTERNAL_ERROR` (exit 1). A late cover import ValueError and a disk publication error still produce `OUTPUT_FAILED`. All injected failures preserved the previous destination and left no staging file.

Ruff C901 scores changed from 16 to 7 for `compare_chapters`, 13 to 6 for `_generated_blocks`, 17 to 13 for `inspect_stories`, 17 to 10 for `_compare_body_fields_and_links` and 29 to 8 for `parse_response`. The chapter checks group four report-wide dependencies. The TOC entry helper takes the paragraph range and shared coverage set explicitly. Per-story extraction passes temporary maps to the aggregator, which keeps only the body map in the returned index. Further decomposition for a numerical threshold alone is deferred.

The four fixed-path sample runs repeated check, build and source audit. Before and after JSON and SHA-256 digests of every decompressed ZIP member matched exactly. The extra bookmark control preserved its text and imported bookmark after Word refresh. Strict source audit matched one cover block and one chapter, with section starts at pages 1 and 2 and body start at page 2.

Open XML SDK 2.9.1.0 targeting Office 2013 reported zero errors for all four example drafts and the bookmark draft. The separate Word-saved bookmark control produced one SDK enumeration diagnostic for `useWord2013TrackBottomHyphenation` in settings.xml. The setting appeared after Word saved the document. No compatibility settings were stripped.

### Candidate checks and benchmark

The sandbox quick suite passed 225/225. The elevated coverage run passed 224 and skipped the low-integrity case, which also passed separately in the sandbox. Combined coverage was 90% with 1,962 of 2,308 branches covered. Lock, lint, formatting, type checks, documentation links, both package build paths, isolated CLI and Skill deployment, upgrade and rollback passed. All 15 installed-wheel Word integration tests passed in 178.937 seconds.

Three fresh processes per command gave these medians, including startup. Peak memory uses the largest observation across commands. The earlier measurements did not alternate runs with this candidate, so these numbers do not establish a speedup.

| Sections / images | Check (s) | Build (s) | Source audit (s) | Peak MiB |
| --- | --- | --- | --- | --- |
| 10 / 10 | 0.174 | 0.304 | 0.220 | 41.8 |
| 100 / 10 | 0.223 | 1.143 | 0.423 | 61.2 |
| 100 / 100 | 0.271 | 1.330 | 0.444 | 63.4 |
