# External DOCX cover design

**Status** — [v0.9.0](https://github.com/Kealvynn/AgentDocxKit/tree/v0.9.0) passed formal acceptance and was tagged. See the [backlog](../TODO.md). Sections 1–6 describe intended behavior. Section 7 records prototype results. Sections 8–12 document preparation, import, output comparison and pagination. Verifying a one-page external cover requires the manifest and desktop Word.

## 1. User workflow

For a complex institutional cover, complete and save a one-page `cover.docx` in Word. The agent maintains Markdown chapters and layout, importing the editable cover as the first section on rebuild. Edit the source cover to keep the delivered document consistent.

```toml
schema_version = 1
profile = "layout.toml"
front_sources = ["chapters/00-abstract.md"]
sources = ["chapters/01-introduction.md", "chapters/02-method.md"]

[cover]
docx = "cover.docx"
```

- Project manifests only. Resolve paths relative to the manifest under project path rules. When specified, `docx` must be nonempty and the sole cover key. Other keys, even empty ones, trigger `PROJECT_INVALID`.
- Omitting cover or using title, subtitle, logo, logo_alt and fields preserves existing behavior. Single Markdown files remain unchanged. Cover styles in layout.toml apply only to minimal covers.
- External covers replace the generated title page. The core property title comes from source metadata or defaults to empty. Enforce the 255-character limit at the source location. Exclude cover text from title inference.
- Keep the CLI unchanged. Exclude placeholder replacement and general DOCX concatenation. Preserve the source file and editable content.

## 2. Scope and rejection criteria

| Object | Initial scope | Checks |
|---|---|---|
| Main document | One populated section with text, line breaks, tabs, numbering and tables | Reject explicit breaks, effective page breaks before paragraphs and extra sections. Respect disabled values and ignore cached pagination hints |
| Tables | Merged cells, widths, borders, shading and alignment | Validate grids, rows and cells including nested tables and those in headers and footers |
| Images | Fully decodable embedded inline images | Preserve size and cropping. Reject floating or linked images |
| Headers and footers | Static text, images and tables with the effective first-page appearance | Check all referenced variants. Reject page numbers and other fields |
| Links | External hyperlinks and internal jumps unsupported | Identify the containing part without downloading targets |
| Complex objects | Text boxes, WordArt, charts, SmartArt, OLE, comments, revisions, footnotes, endnotes, macros and altChunk unsupported | Report the part, object and possible remedy during check |

The first version rejects simple and complex fields throughout the cover, headers and footers, including automatic dates. Convert dates to static text. Ordinary static paragraphs remain valid.

Static checks establish structure and importability. Fonts, line heights and the final section break paragraph can cause overflow. Confirm page count in desktop Word on the final refreshed copy. Report any content that cannot be migrated reliably rather than silently dropping it.

## 3. Data flow and responsibilities

```text
report.toml → load_project → MinimalCover | DocxCover | None
prepare → validate → prepare_resources → PreparedDocxCover
        → fingerprint the effective layout and prepared resources
build   → render report → import cover → save atomically
audit --source → prepare → read output independently → compare content and structure
audit --require-word → collect physical pages → evaluate page count in Python
```

| Location | Responsibility |
|---|---|
| domain/project.py, source/project.py | Model mutually exclusive cover types. Store the resolved path only in DocxCover.path |
| preparation/resources.py, ooxml/cover.py | Read once for digest and parsing, validate parts and resources and return PreparedDocxCover |
| preparation/validation.py, preparation/document.py, pipeline.py | Validate titles, aggregate diagnostics, compute fingerprints and check output conflicts. Continue reporting errors in readable chapters |
| rendering/document.py, rendering/frontmatter.py | Control automatic titles and minimal covers while retaining abstract, TOC and body flow |
| ooxml/cover_import.py | Import styles, numbering and relationships and isolate sections |
| Existing audit modules | Share StoryIndex and section positions across independent structure, cover, chapter and layout checks |
| word/desktop.ps1, word/protocol.py, inspection/pagination.py | Collect layout evidence, validate protocol and apply project rules respectively |

Use one cover snapshot per preparation. Decode each image part once while retaining all reference positions. Copy required nodes before import to preserve prepared data. Avoid retaining raw bytes, a full document and a complete XML copy together.

Include the cover path in build conflict checks and keep it outside Markdown chapter lists. Even with --force, return `OUTPUT_INPUT_CONFLICT` for cover overwrites. Check accepts no output path. Refresh knows only its input and output. Use a separate copy because undisclosed manifest resources cannot be protected.

### Fingerprint

Keep existing JSON serialization, digest algorithm and identifier prefix for older projects. Only external covers use the following input to the same serializer.

```json
{"profile": {}, "cover_sha256": "<SHA-256 of original cover bytes>"}
```

Populate profile with the effective layout. Exclude path and modification time. Rebuild after a save changes source bytes. Check, build and audit share the calculation and existing JSON fields. A failed cover preparation cannot yield a valid external cover fingerprint from layout alone.

## 4. Import strategy

### 4.1 Complete the report and prepend the cover in memory

**Selected approach.** The generator owns the main document. Finish report styles, numbering, references and footers first. Allocate free IDs for the cover and save once. Numbering can still read the maximum ID at initialization. Minimal covers retain their existing flow.

Handle automatic title suppression and minimal cover rendering independently. Passing an empty cover to front_matter must keep Markdown titles hidden. Preserve _ADKBodyStart and chapter bookmarks.

| Abstract | TOC | Final sections |
|---|---|---|
| No | No | Cover → body |
| Yes | No | Cover → abstract → body |
| No | Yes | Cover → TOC → body |
| Yes | Yes | Cover → abstract and TOC → body |

Move the cover's final sectPr into the closing paragraph properties and preserve the report's final body section properties. Start the original first section on a new page without stacking manual breaks. Always add a dedicated break paragraph with exact 1 pt spacing, zero before and after, keep-with-next disabled and no page break before. Keep content paragraphs and existing report sections intact.

The break paragraph occupies space. If a full cover overflows, ask the author to reserve room in the source. Avoid automatic scaling.

### 4.2 Isolate pages, headers and footers

Preserve cover paper size, orientation, margins, header and footer distances and first-page settings. The report follows layout.toml. Start body numbering at footer.start_page. Prevent cover footer inheritance when page numbers are disabled.

Inspect default, first and even references immediately after the cover. Keep existing targets. Create empty parts for missing references that would inherit the cover. Preserve later inheritance. Resolve actual chains to detect leaked text and images as well as PAGE fields.

Odd/even settings apply globally. Preserve the report settings, copy all static variants and isolate the next section. Initially accept covers using first or default on page one only when equivalent display is possible under target settings. Reject dependence on special starting numbers or even-page variants.

### 4.3 Copy reachable dependencies only

1. Collect resources from the cover body, section properties and referenced headers and footers. Distinguish package infrastructure from content dependencies. Ordinary settings and font tables are valid.
2. Allocate and register IDs before traversing dependencies. Follow basedOn, link, next and reverse style references from numbering. Track visited nodes. Avoid style ID and display-name collisions and omit global default flags. Bind unstyled paragraphs and tables to cover defaults.
3. Resolve default formatting and theme references including fonts, colors and conditional table styles. Localize resolved values while preserving the target theme, docDefaults and global settings. Clear effective cover outline levels and verify TOC exclusion.
4. Copy required abstractNum and num definitions, remap both directions and preserve starts and restarts. Avoid drawing IDs, bookmark names and IDs and generator-reserved markers.
5. Map relationships by source part and rId to each destination part. Identical rIds in the body and header may point to different images. Reuse image decoding and package writing. Reject dangling relationships and unsupported active content.

## 5. Acceptance criteria

### 5.1 Two independent checks

- **Input freshness.** `audit --source` recomputes the fingerprint. Changes trigger `DOCX_PROFILE_MISMATCH` for layout or cover changes. Missing fingerprints follow the strict rules in effect at that stage.
- **Output integrity.** Extract content from the actual first section and effective headers and footers and compare it with the prepared cover. Detect edits even with an unchanged identifier. Without --source report only independently verifiable output facts.

Use StoryIndex.positions to locate the first section end. Require a subsequent section and a boundary before body start that excludes front chapters and TOC. Reject missing body start, absent cover and overlaps. Valid extra sections at the end must preserve detection. No _ADKCover bookmark is needed.

Compare text, breaks, tabs, table rows, columns, merges, cell contents, image positions and content, and effective headers and footers in block order. Allow Word to split runs, reorder relationship IDs and insert editing markers. Resolve each image at its occurrence. Compare bytes first, then decoded dimensions and RGBA pixels if bytes differ. Report changed pixels and decoding failures even after lossy Word compression. Equal counts alone cannot establish image equality. Structural checks offer no pixel-perfect rendering guarantee.

Exclude only verified cover ranges from chapter comparison. Apply cover-specific content rules. Global field, link, bookmark, image and table checks still cover all relevant parts. Header and footer tables stay outside body data table counts.

### 5.2 Desktop Word

PowerShell reads section starts using Word Range.Information(3) and returns word_layout.section_start_pages. Private protocol v3 requires a nonempty, nondecreasing integer array starting at 1 and bounded by the page count. Python validates it and compares section counts with the DOCX structure. External covers need at least two sections starting on physical pages 1 and 2 respectively. Structural checks independently require a new page for the next section to rule out continuous breaks sharing page two. Missing evidence precludes acceptance. Existing rules cover printed body pages, TOC, blank pages and headings.

One-page acceptance establishes pagination only. During stage 0 and before release, compare the source and refreshed first pages in Word on the same machine with the same fonts. Record logo, wrapping, tables, headers, footers, editability and any unreviewed items. Unavailable Word means a skip and failed strict acceptance.

### 5.3 Proposed diagnostics

| Scenario | Suggested codes |
|---|---|
| Unreadable or empty | COVER_DOCX_READ_FAILED, COVER_DOCX_EMPTY |
| Multiple sections or explicit breaks | COVER_DOCX_SECTION, COVER_DOCX_PAGE_BREAK |
| Fields, unsupported objects or invalid relationships | COVER_DOCX_FIELD, COVER_DOCX_UNSUPPORTED, COVER_DOCX_RELATIONSHIP |
| Missing boundary, content mismatch or inheritance leak | DOCX_COVER_MISSING, DOCX_COVER_CONTENT_MISMATCH, DOCX_COVER_INHERITANCE |
| Incorrect cover length | WORD_COVER_PAGES |

Deduplicate codes against the diagnostic table during implementation. Include source path, part, available paragraph or table coordinates, expected and observed differences and a remedy. Avoid logging full names or student IDs by default.

## 6. Verification commands

Run from the example directory after implementation using distinct output names.

```powershell
agentdocxkit check report.toml --show-profile --format json
agentdocxkit build report.toml -o draft.docx
agentdocxkit refresh draft.docx -o final.docx
agentdocxkit audit final.docx --source report.toml --require-word
```

See the [README](../README.md#development-and-testing) for current release criteria. Keep real institutional templates and personal reports in the private benchmark repository. Use synthetic data in public examples.

## 7. Stage 0 experiments · 2026-12-22

### Samples and reproduction

Read-only inspection covered three submitted.docx files from the private benchmark repository and two distinct course templates after content deduplication. All submissions began with inline images and tables. Two first sections referenced three footer variants. All five documents used accent1 4F81BD. None contained wp:anchor or w:txbxContent. The technical proposal template contained REF and SEQ fields, precluding direct static cover import. This inventory informed sample selection only. No private document was imported into Word.

Run from the repository root using Python 3.12 with project dependencies, interactive Windows desktop Word and pdftoppm on PATH. Use a fresh directory each time. Run the Word script only on generated experiment files.

```powershell
$env:PYTHONPATH = "$PWD/src"
.venv/Scripts/python.exe -B scripts/experiments/cover_probe.py .qa/cover-stage0
& ./scripts/experiments/cover_word.ps1 .qa/cover-stage0
.venv/Scripts/python.exe -B scripts/experiments/cover_compare.py .qa/cover-stage0
```

The [generator](../scripts/experiments/cover_probe.py) removed the minimal cover from the six-page course-report baseline and created a 190 × 260 mm cover. The experiment used a subset of default styles, known theme colors and at most one image per part. Source and target shared language and compatibility mode. The [Word script](../scripts/experiments/cover_word.ps1) updated fields and TOC, saved a copy, reopened, repaginated and exported PDF. The [comparison script](../scripts/experiments/cover_compare.py) compared RGB pixels at 96 dpi, checked source media digests in the output package and wrote comparison.png. Keep experimental ID, page and color constants outside production.

### Word 16.0.17932 results

| Sample | Source pages | Physical section starts | Body physical / printed | Total pages | Changed first-page pixels |
|---|---:|---|---|---:|---:|
| Baseline without cover | — | 1, 3 | 3 / 1 | 6 | — |
| Combined, table only, image only, last paragraph near bottom | 1 | 1, 2, 4 | 4 / 1 | 7 | 0 each |
| Incorrect theme reference retained | 1 | 1, 2, 4 | 4 / 1 | 7 | 2570 |
| Natural overflow without manual breaks | 2 | 1, 3, 5 | 5 / 1 | 8 | 0 on first page only |

- Four positive and two negative cases preserved text, numbering, line counts, starting vertical coordinates and relative physical pages for 50 report paragraphs. TOC pages were 1, 2 and 4. The combined title used SimSun for East Asian text. The first header contained one image. Word successfully edited and undid a table change. Refresh preserved sample PNG digests.
- Spot checks covered the source, combined and incorrect-theme covers, abstract and first body page. All six underlying report pages in the combined sample matched baseline pixels. Table-only and image-only bibliography pages each differed by 209 pixels across repeated exports. The cause was then unknown. Unchanged paragraph metrics cannot guarantee pixel fidelity for arbitrary templates.
- The first attempt changed tables and headers without default style isolation. Reusing the last paragraph for the break then shifted the abstract heading from 72 to 78 pt in image-only and near-bottom cases. A dedicated break paragraph restored 72 pt. Retaining a theme reference changed a red title to blue despite correct page count.
- Automated opening and reopening succeeded without repair mode. Prompts were suppressed, so repair dialogs were unobserved. Poppler initially warned about missing Symbol and ArialUnicode display fonts. Pixel comparisons apply only to this machine. Floating anchors, arbitrary themes, lossy images, all header variants, the full CLI and SDK compliance remained untested. Overflow was measured, with formal diagnosis planned for stage 4.

## 8. Stage 1 implementation and acceptance · 2026-12-22

At this stage `agentdocxkit check report.toml --show-profile --format json` verified static input rules. Natural overflow could still pass pending stage 4. Stage 0 scripts stayed outside production builds.

- [Configuration parsing](../src/agentdocxkit/source/project.py) preserved manifest-relative paths and Markdown order. DocxCover had no title field. Title errors pointed to the first source, or the manifest for minimal covers.
- [Resource preparation](../src/agentdocxkit/preparation/resources.py) stored the [cover snapshot](../src/agentdocxkit/ooxml/cover.py) in PreparedResources.cover_docx. One read supplied SHA-256 and the parsed document. Import would copy required nodes. Main and referenced header and footer parts shared an image cache. [Package checks](../src/agentdocxkit/ooxml/package.py) supplied relationship, table and image rules with actual parts and reference positions.
- [Preparation](../src/agentdocxkit/preparation/document.py) calculated fingerprints after resource processing. Absent and minimal covers retained the original algorithm. Cover failures withheld a valid digest while collecting independent chapter errors. Input and build output conflicts took precedence with OUTPUT_INPUT_CONFLICT.
- Temporary COVER_DOCX_PENDING blocked publication before import was connected. For external covers, audit --source still read structure and fingerprints while withholding the minimal-cover chapter check and delivery approval. Stages 2 and 3 removed build and audit guards respectively.

### Word input acceptance

Desktop Word 16.0.17932 edited, repaginated and saved variants of the stage 0 combined cover. The same Markdown and effective layout pointed to different local covers. Results below cover input checks.

| Word operation | Physical pages | check / prepare result |
|---|---:|---|
| Ordinary Save As | 1 | Passed, fingerprint prefix 8ee182a7 |
| Edit information table row 2, column 2 | 1 | Passed, fingerprint prefix ff583419 |
| Insert PAGE in first-page footer | 1 | COVER_DOCX_FIELD |
| Enable page break before title | 2 | COVER_DOCX_PAGE_BREAK |
| Insert external hyperlink | 1 | COVER_DOCX_UNSUPPORTED |
| Insert next-page section break | 2 | COVER_DOCX_SECTION |

Forced builds targeting either valid input were rejected and preserved file bytes. All four negative cases exited 2 with empty fingerprints. Save As can change package bytes. See the separate [same-content rename regression](../tests/test_cover_docx.py). These results leave style dependencies, numbering maps and cross-document appearance unverified.

## 9. Stage 2 implementation and acceptance · 2026-12-22

### Implementation

The [renderer](../src/agentdocxkit/rendering/document.py) configured dedicated styles only for minimal covers. External covers retained Markdown properties and suppressed the visible title page. The [importer](../src/agentdocxkit/ooxml/cover_import.py) prepended the cover after report generation before one atomic save. After 0.9.0, check reused style, numbering and bookmark import on an in-memory copy to verify referenced dependencies without rereading covers or decoding images twice. Missing dependencies, unmatched bookmarks and picture bullets trigger COVER_DOCX_UNSUPPORTED. Unexpected build import errors return OUTPUT_FAILED and preserve output. Body, headers and footers share a bookmark allocator. wp:docPr and pic:cNvPr avoid corresponding target IDs separately. Source audit compares paper dimensions, orientation, four margins, gutter, header and footer distances and first-page settings using DOCX_COVER_CONTENT_MISMATCH.

- Clone the body and referenced headers and footers. Resolve images by part. Reuse the destination part for repeated source references. Break inheritance for each cover variant in the report's first section, retaining existing parts and later sections. Reject special page starts during preparation.
- Allocate style and numbering IDs on demand. Register mappings before processing nodes to avoid cycles through linked styles and reverse numbering references. Rename bookmarks to CoverMark plus digits. Assign body outline level. Bind unstyled paragraphs and tables to source defaults. Isolate paragraph and character defaults in a base paragraph style.
- Keep theme references when values match. Localize fonts and colors when they differ. Testing covered Latin and East Asian fonts and accent1. East Asian theme fallback covers some Chinese, Japanese and Korean settings. Complex scripts, arbitrary theme transforms and cross-mode pixel fidelity remain unconfirmed.
- [Regression tests](../tests/test_cover_docx.py) cover colliding styles, numbering cycles, reserved bookmark conflicts, identical image relationship IDs, repeated images, inheritance, later sections, output protection and unchanged source files. Stage 3 removed the remaining COVER_DOCX_PENDING guard.

### Reproduction and evidence

Run from the repository root with a fresh directory, desktop Word and pdftoppm. With --build, five cases use production builds while drift retains the prototype defect as a negative control.

```powershell
$env:PYTHONPATH = "$PWD/src"
$d = ".qa/cover-stage2-repro"
uv run --locked --python 3.12 python scripts/experiments/cover_probe.py $d --build
& scripts/experiments/cover_word.ps1 -Directory $d
uv run --locked --python 3.12 python scripts/experiments/cover_compare.py $d
```

Local Word 16.0.17932 opened files, updated fields and TOCs, saved copies, reopened them and exported PDFs. Evidence is in .qa/cover-stage2-final/. Automation suppressed dialogs and visible prompts were unverified.

| Sample | Total pages | Physical section starts | Body physical / printed | Comparison |
|---|---:|---|---|---|
| No cover | 6 | 1, 3 | 3 / 1 | Baseline |
| Combined, table only, image only, near bottom | 7 | 1, 2, 4 | 4 / 1 | Zero differing cover pixels at 96 dpi. Combined cells supported editing and undo |
| Overflow control | 8 | 1, 3, 5 | 5 / 1 | Second section started on page 3, requiring stage 4 rejection |

All five reports matched baseline text, numbering, line counts, starting vertical coordinates and relative pages across 50 paragraphs. Table-only and image-only bibliography pages each differed by 209 pixels. PDF streams showed Word splitting drawing commands after “Claude E. Shannon.” and positioning the English title independently. Differences stayed on that line with unchanged wrapping and pagination. The comparison retained those differences.

Additional tests covered first-chapter breaks, three header and footer variants, cover titles and numbered lists. Reports with no front content, TOC only, abstract only and both started the body on physical pages 2, 3, 3 and 4 respectively. The abstract-only case disabled numbering. The other three started at 7. Word Footer.Range.Text returned 1 while PDF footers showed 7, matching adjusted body and TOC numbers. The disabled footer was empty. Cover and two body lists each showed 1, 2. The TOC included only top-level body headings. No cover header or footer text leaked.

Open XML SDK 2.9.1 in Office 2013 mode found zero errors across five main and four combination builds. Each of nine Word saves produced one settings.xml enumeration error for useWord2013TrackBottomHyphenation. The no-cover control also went from zero to one after saving. See sdk-final.log and sdk-control.log. Saved copies failed strict validation with this SDK. Errors and Word settings were preserved.

## 10. Stage 3 output content acceptance · 2026-12-22

### Evaluation

1. `audit --source` prepares the current manifest and checks input fingerprints independently. Changing only the source cover triggers DOCX_PROFILE_MISMATCH on the old output. Visible differences also trigger content findings. Editing only the output leaves the build fingerprint intact, so item-level comparison remains necessary.
2. [First-section inspection](../src/agentdocxkit/inspection/cover.py) reuses main-document node positions, TOC fields, chapter bookmarks and body start. Require a dedicated closing paragraph followed by a new page. Exclude chapter starts, TOC and body start from the cover boundary. Allow valid additional sections at the end.
3. Compare paragraphs, tables, rows, cells and nested content in order. Preserve spaces, tabs and line breaks while ignoring run splits, proofing and editing marks. Resolve image bytes by part and rId. Accept identical bytes directly. Otherwise compare dimensions and RGBA digests per frame. Global decoding and relationship checks run independently.
4. Compare first-page settings and default, first and even variants. Treat a Word-generated footer containing only one empty paragraph as absent. Resolve inherited references section by section to detect reuse of nonempty cover parts. Equal text in independent parts cannot establish a shared relationship.
5. Exclude cover content from chapter ranges and business object counts only after verification. Structural checks still visit tables, fields, images and bookmarks in the main document and all headers and footers. For uncertain cover boundaries, inspect chapter interiors while skipping outside-block checks that depend on complete boundaries to avoid duplicate findings.

### Output and limitations

- `evidence.source_checked` records whether comparison ran. Read `structure_status` and diagnostics for the outcome. Without a manifest, standalone structural checks count unidentified cover objects in the main document. For external covers, `source_comparison.cover_blocks_checked` counts verified top-level blocks excluding the break paragraph, or 0 for unverified ranges.
- DOCX_COVER_MISSING identifies boundary issues. DOCX_COVER_CONTENT_MISMATCH gives the part, block and applicable row and column. DOCX_COVER_INHERITANCE identifies section, variant and part. Diagnostics point to the source DOCX while protecting personal data. Preparation and audit share restrictions including forbidden fields.
- Comparison cannot reproduce Word fonts, displayed list numbers, cropping or every layout detail. Check overflow through live pagination. At this stage, even after `--require-word` passed, reviewers still had to confirm that section two began on physical page 2.

### Acceptance evidence

[Output mutation tests](../tests/test_audit_cover.py) covered names, student IDs, tabs, breaks, removed and merged tables, image and text order, deleted or equally numerous replacement images, headers, footers, fields, boundaries, later inheritance, global table and image relationships, stale covers and rebuilding. Positive controls used lossless re-encoding, split text and extra final sections. [Desktop Word integration](../tests/integration/word_roundtrip.py) added round trips and change detection for covers with images, headers, footers and tables.

Local evidence is in .qa/cover-stage3/. Rebuilding and refreshing the combined manifest from section 9 passed strict Word checks. The report had 7 pages with body starting on physical page 4. All 3 cover blocks, 4 chapters, 7 REF fields, 6 SEQ fields and 6 target bookmarks matched. Editing row 2, column 2 of the first table in Word and saving preserved the fingerprint. Audit exited 2 with a single diagnostic identifying that cell. See audit.json and tampered.json.

All 10 stage 2 builds and 10 corresponding Word saves passed structural comparison in comparison.log. The overflow control matched source content despite exceeding one page. The SDK enumeration issue in section 9 remained open.

## 11. Stage 4 pagination and visual review · 2026-12-23

Using desktop Word 16.0.17932, run `python scripts/experiments/cover_probe.py .qa/cover-stage4 --build` in the development environment. Run the four commands in section 6 with report/full.toml. For the extended case, copy report, append 32 short paragraphs to 01-sampling.md, rebuild, refresh and run a strict audit. Use report/overflow.toml for overflow.

| Output | Total pages | Physical section starts | Body start physical / printed | Printed TOC pages | Strict acceptance |
| --- | --- | --- | --- | --- | --- |
| Combined | 7 | 1, 2, 4 | 4 / 1 | 1, 2, 4 | Passed |
| Extended | 8 | 1, 2, 4 | 4 / 1 | 1, 3, 5 | Passed |
| Overflow without explicit break | 8 | 1, 3, 5 | 5 / 1 | 1, 2, 4 | Structure passed, layout failed |

Both positive TOCs included only two chapters and the bibliography. Word read 7 REF fields displaying `(1)`, `(2)`, `图 1`, `[1]`, `(2)`, `表 1` and `代码 1` in order. Opening the combined build and both refreshed copies with visible windows and all alerts required no intervention or repair.

A same-paper sample with a continuous break started sections on pages 1 and 1. Adding 42 empty paragraphs to the source cover produced starts of 1 and 3. Both cases and the overflow sample triggered WORD_COVER_PAGES with exit 2. When section counts match, actual is the difference between start pages, zero for a shared page. Otherwise expected and actual describe structural and measured section counts. Invalid protocol evidence is a Word operation error. Without source or when Word skips execution, no one-page conclusion is available.

We exported PDFs on the same machine, reviewed every combined page and compared the source cover and extended TOC. Logo position, single-line red title, information table borders and merged row, upper-left header image and text and lower-left footer matched. The abstract followed the cover. Abstract and TOC had no cover headers, footers or page numbers. Equations, figures, tables and captions on the first body page were intact. Footer numbering ran from 1 through the bibliography. Combined, table-only, image-only and near-bottom covers each had zero differing pixels at 96 dpi. Deliberate theme drift produced 2570 differences. Image-only and table-only bibliography pages still differed by 209 pixels each.

Passing layout checks establishes only the tested conditions. Private institutional templates, floating objects, other fonts and Word versions were outside scope. Section 9 tracks the outstanding SDK enumeration issue.

## 12. Stage 5 examples, regression and release · 2026-12-23

The [external cover manifest](../skills/agentdocxkit/assets/course-report/external.toml) shares chapters, layout and checks with the generated cover example. Copy the entire directory and follow the [project instructions](../skills/agentdocxkit/references/project.md#external-docx-cover). At that release, the source distribution supplied the Skill and the wheel supplied the CLI. Isolated checks verified chapters and fields with three additional matching blocks required for the external cover. Word round trips shared page, TOC and reference assertions across both manifests.

Strict checks passed on the same machine with Word 16.0.17932. The report had 6 pages without a cover and 7 with either cover. Word PDF export and 72 dpi rendering gave matching PNG digests for the source cover and delivered first page. A long-document regression showed Word inserting w:lastRenderedPageBreak inside inline equations. Comparison ignores that pagination hint and still rejects changed numbers.

Open XML SDK 2.9.1 in Office 2013 mode reported zero errors for the synthetic source cover, three builds above and four release example builds. Each of the three Word-refreshed copies had one error in the sixth compatSetting in /word/settings.xml for useWord2013TrackBottomHyphenation. The no-cover control reproduced the incompatibility between this Word save and the older validator. Original files and failures were preserved without filtering. The SDK release result covers builds only. Tasks requiring refreshed copies to pass this SDK remained unsatisfied. Other Word and SDK versions were untested.

Formal acceptance used a clean tagged checkout at ec11d3d. All four example builds passed SDK validation and 10/10 desktop Word tests passed. Git explicitly stores DOCX as binary. The synthetic cover in the source archive matched the repository file byte for byte. See the [historical record](https://github.com/Kealvynn/AgentDocxKit/blob/v0.9.2/TODO.md) for separate commit, CI, package digest and private regression results.
