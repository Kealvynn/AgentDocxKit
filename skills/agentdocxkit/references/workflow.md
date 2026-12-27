# Build and acceptance

## Choose the input

Run commands in the user's project. Use `report.toml` for multiple files. A layout specified there needs no extra argument. For a single `report.md` with a custom layout, use the same profile for all three commands that read source. Choose fresh output names each run to avoid confusing previous results with current ones.

~~~powershell
$source = 'report.toml'
$layout = @()
# For a single file with a custom layout, use these two lines instead
# $source = 'report.md'
# $layout = @('--profile', 'layout.toml')

agentdocxkit check $source @layout --show-profile --format json
if ($LASTEXITCODE) { throw 'Correct the source or layout first' }
agentdocxkit build $source @layout -o draft.docx --format json
if ($LASTEXITCODE) { throw 'Build failed' }
~~~

During drafting, run `check` alone. Verify requirements against `profile.effective`. If a chapter is missing, resolve local errors first and check cross-chapter references once the manifest is complete. Choose another output name if necessary. Use `--force` only for a disposable, reproducible copy.

## Complete delivery with desktop Word

Reuse the variables above. Refresh creates a new copy and audit reads it without modification. Check each exit code.

~~~powershell
agentdocxkit refresh draft.docx -o review.docx --format json
if ($LASTEXITCODE) { throw 'Refresh failed. Do not reuse an old review.docx' }
agentdocxkit audit review.docx --source $source @layout --require-word --format json
if ($LASTEXITCODE) { throw 'Strict acceptance failed' }
~~~

For manual refresh, copy the document first. Press Ctrl+A and F9 in Word to update body fields. Right-click the TOC and choose “Update entire table”. Save, close and audit the saved copy. Disclose manual steps. Rebuild from source after every revision.

## When Word is unavailable

~~~powershell
agentdocxkit audit draft.docx --source $source @layout --format json
if ($LASTEXITCODE) { throw 'Structural checks failed' }
~~~

Report structural checks, measured pagination and delivery readiness separately. Missing images or excessive length can block delivery even when structure passes. Report only verified structure and flag TOC updates, reference refresh and pagination as pending. `--word` allows a skip. `--require-word` treats a skip as failure. See [troubleshooting](troubleshooting.md) for restricted environments, timeouts and Protected View.

## Reading JSON

| Step | Verify before delivery |
| --- | --- |
| Every command | Exit code 0, top-level `status = "ok"`, correct version and output path |
| check / build | Review each entry in `diagnostics`. Resolve `FIGURE_PLACEHOLDER` and consider converting `LITERAL_CITATION` to a field |
| refresh | JSON protocol v2 reports `word_refresh.status = "passed"`. Verify TOC, SEQ and REF counts |
| audit | `evidence.structure_status = "passed"`, matching and expected chapter counts agree in `source_comparison`, and `profile.fingerprint` equals `profile.build_fingerprint` |
| Word layout | `evidence.word_layout.status = "passed"`. Verify active rules, `issues`, page count, heading start pages and TOC page numbers |

After a successful refresh, `word_refresh.reference_fields` counts only saved main-document REF fields outside the TOC. `toc_page_references` and `other_page_references` count PAGEREF fields inside and outside the TOC respectively. `reference_updates` counts explicit REF and PAGEREF updates during initialization and pagination passes, excluding internal Word operations during TOC updates. `pagination_passes` counts convergence checks. Field counts should remain stable across refreshes. Update counts may vary.

Both `source_comparison` and `profile` are under `evidence`. Exit 1 usually indicates I/O, generation or Word execution errors. Exit 2 indicates invalid input, structural or layout violations, or skipped strict pagination. A skipped refresh returns 1. Length violations or image placeholders block delivery even with valid structure. See [common diagnostics](troubleshooting.md#common-diagnostics).

When available, diagnostics include the Markdown path and line. `page` counts physical pages from the start of the file. `display_page` uses the section's page numbering. With a cover, abstract and TOC, printed body page 1 may be physical page 4.

## Spot checks and delivery

- `audit` records section geometry, margins, directly declared properties of key paragraph styles, object counts, fields and sequences in `evidence`. It checks fields, bookmarks, image and link relationships, table grids and row properties in the body, headers and footers, and decodes embedded images. Without `--source`, `evidence.source_checked` is false and only structure is verified. Check external website availability manually. Dimensions use centimeters or points. Line spacing uses multiples or points according to its rule.
- `audit --source` compares chapter boundaries and block order, paragraph and nested list text, captions, table cells, literal code, image digests, equation text and main operations, bibliography entries, reference targets and order, sequence field types and counts, and sequences inside identified targets. `evidence.source_comparison` contains counts. Missing or reordered chapters identify source files. Older outputs support standalone structural audits. Rebuild if an old `cantSplit` triggers `DOCX_TABLE_SPLIT_VALUE`. Rebuild multi-file projects before acceptance to establish chapter boundaries.
- Generated covers are checked for title, subtitle, logo, field order, labels and prefilled values. Verify manually completed blank fields separately.
- For an external DOCX cover, `audit --source` also compares first-section paper size, orientation, margins, gutter, header and footer distances, first-page settings, text, images, tables and all header and footer variants. Later sections must release cover parts. On success, `source_comparison.cover_blocks_checked` counts cover blocks and `objects` excludes the cover. With `--require-word`, Word also checks the section count and physical start pages 1 and 2 for the first two sections. Compare wrapping, logo, tables, headers and footers against the source cover.

A successful refresh returns the published path. If `REFRESH_CLEANUP` appears, remove the reported staging directory once unlocked. A failed refresh returns a null output. On POSIX, no-clobber publication requires hard links and the resulting file can be private to its owner.

Use local image paths and embed pictures. Explicit network and device prefixes are unsupported. Check file links from the delivery folder even after a passing audit. Offline checks do not verify target availability. Source comparison checks quote, table text and code roles. External covers need populated body content and cannot use document backgrounds or rely on custom default tab intervals. Report-wide settings apply to every section.

Spot-check the cover, list numbering, fonts, link destinations, TOC, object sizes, equation symbols, printed page numbers and page breaks. Structural checks have limited coverage of content controls, revisions and floating objects. Keep sources, manifest, layout, resources and tool version. Report the delivered path, checks, measurements and open issues. See [pagination review](troubleshooting.md#pagination-review) when rebuilding older reports.

After refresh, the [lab example](../assets/course-report/report.toml) should contain 5 SEQ fields, 7 REF fields, 3 TOC PAGEREF fields and one TOC. The appendix starts on a new page outside the TOC. The bibliography appears in the TOC without a chapter number. The recalculated result is 0.1123. These counts and length limits apply only to this example.

### Example layout record

Read `evidence.layout_checks` for rules after merging defaults. A false flag, zero page or line limit, or empty heading level list disables that restriction. Without source, only defaults apply. An absent `word_layout` means no request. `skipped` means no execution, `error` means execution failed, `failed` indicates violations and `passed` covers active rules only. For zero counts, verify that applicable objects exist.

For example, structure and Word checks passed with 7 pages against `max_pages` of 8. With `table_splits` false, split tables were unchecked. Continuous numbering leaves PAGE fields initially blank. Verify printed numbers after refresh. Unverified EMF/WMF images block delivery. Replace them with decodable bitmaps and rebuild.

Source comparison checks text, equations and reference positions in order within paragraphs, tables and captions, preserving word spacing and code whitespace. It checks physical cell spans and merges, paper size, orientation and four margins per body section with a one-twip tolerance. The first body section follows the configured start. Subsequent populated sections should continue numbering. Final page numbers and page breaks require Word.

Structural audits resolve numbering instances and levels bound to paragraphs or styles and compare patterns, starts, groups and restarts for headings, lists and bibliographies. Default caption categories are `图`, `表`, `公式` and `代码`. Custom English captions retain these categories. Rebuild old Listing sequences from source.

With source, Word checks whether each body heading has the expected numbering status. `WORD_HEADING_NUMBER` flags unexpected or missing numbering. `WORD_HEADING_COUNT` signals a count mismatch. Manually verify exact numbers, list continuation, final styles, content controls, revisions, floating objects, comments, footnotes, endnotes, the cover and header and footer text. The fingerprint confirms only the configuration recorded at build time.
