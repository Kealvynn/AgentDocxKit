# Troubleshooting and rebuilding

Start with the failing command's exit code, `diagnostics`, `word_refresh.reason` or `evidence.word_layout.issues`. Fix the earliest source error by path and line. Rebuild and repeat [acceptance](workflow.md).

## Common diagnostics

Look up the code below. Groups help navigation. Read severity from the current command result.

### Input and layout

| Code | Meaning and remedy |
| --- | --- |
| `DOCX_BODY_PAGE_SETUP` | Check each body section's dimensions, orientation and four margins against the layout. Allow one twip for rounding. |
| `DOCX_SOURCE_NUMBERING` | Verify automatic heading and list numbering, levels, start values, continuations and independent list restarts. Rebuild and refresh. |
| `TOC_EMPTY` | The enabled TOC has no entries. Check levels, front and body heading toc flags and bibliography toc_level, or disable the TOC. |
| `DOCX_FIELD_SEMANTICS` | Check locked fields, SEQ resets, REF hyperlinks and citation numbering switches, and TOC range. Rebuild and refresh. |
| `DOCX_TOC_ENTRY` | Check cached TOC count, levels, titles and inline equations. Update the entire TOC and retest. |
| `INPUT_TYPE`, `INPUT_READ_FAILED`, `INPUT_ENCODING` | Verify input type, readability and UTF-8 encoding. |
| `INPUT_PREPARATION_FAILED` | Check paths, files and preparation environment using the error details. |
| `PROJECT_TOML_INVALID`, `PROJECT_INVALID` | Check manifest TOML syntax and project field constraints respectively. |
| `PROJECT_METADATA_LOCATION` | Place title and subtitle in the first source only. |
| `PROFILE_TYPE`, `PROFILE_READ_FAILED`, `PROFILE_ENCODING` | Check layout type, permissions and UTF-8 encoding. |
| `PROFILE_TOML_INVALID`, `PROFILE_INVALID` | Check layout TOML syntax, field types and ranges. |

### Source and resources

| Code | Meaning and remedy |
| --- | --- |
| `MARKDOWN_DEPTH`, `MARKDOWN_INVALID` | Reduce nesting and correct unsupported Markdown. |
| `DOCUMENT_INVALID`, `TITLE_TOO_LONG` | Fix document constraints as directed. Document property titles allow 255 characters. |
| `CAPTION_MULTILINE` | Keep captions on one line. |
| `DUPLICATE_ID`, `REFERENCE_NOT_FOUND`, `NUMBER_REQUIRED` | Use unique IDs and existing targets with numbering enabled. |
| `LINK_INVALID`, `HEADING_NOT_FOUND` | Correct link paths or heading anchors. |
| `TABLE_TOO_WIDE` | Split tables wider than 63 cells per row by column, retaining identifying columns. |
| `TABLE_EXTRA_CELLS`, `TABLE_WIDTH_TOO_SMALL` | Check column counts, escape pipes and allow at least one twip per column after conversion. |
| `MATH_INVALID` | Check math commands and paired delimiters. Split separate equations into individual blocks. |
| `IMAGE_READ_FAILED`, `IMAGE_INVALID`, `IMAGE_SIZE_INVALID` | Check local paths, decoding and dimensions. |
| `IMAGE_UNVERIFIED` | Convert unverifiable EMF or WMF images to PNG. |
| `LITERAL_CITATION`, `FIGURE_PLACEHOLDER` | Review manual citation numbers and replace missing images before delivery. |

### Output and execution

| Code | Meaning and remedy |
| --- | --- |
| `COVER_DOCX_READ_FAILED`, `COVER_DOCX_EMPTY` | Check path and extension. Save a DOCX containing body text, a table or an inline picture. Headers alone are insufficient. |
| `COVER_DOCX_SECTION`, `COVER_DOCX_PAGE_BREAK` | Keep one section, remove page breaks and disable page breaks before paragraphs. |
| `COVER_DOCX_FIELD`, `COVER_DOCX_UNSUPPORTED`, `COVER_DOCX_RELATIONSHIP` | Convert fields to static text, remove links, reinsert inline images or repair header and footer relationships. For import errors, check style and numbering dependencies, pair bookmarks and use ordinary bullets. |
| `DOCX_COVER_MISSING` | Verify the first section break, body start and front chapter ranges. Rebuild from the manifest. |
| `DOCX_COVER_CONTENT_MISMATCH` | Check generated fields and logo. For external covers, check first-section geometry, text, tables, images, headers and footers by part and block. Verify the source and rebuild. |
| `DOCX_COVER_INHERITANCE` | Unlink later sections from cover headers and footers and restore body page numbers. |
| `OUTPUT_TYPE`, `OUTPUT_INPUT_CONFLICT` | Choose a separate DOCX path to protect manifest, sources, layout, cover, logo and images. |
| `REFRESH_CLEANUP` | Refresh succeeded. Remove the reported staging directory when unlocked. |
| `OUTPUT_EXISTS` | Choose another output path. Use --force only after confirming replacement. |
| `OUTPUT_PERMISSION`, `OUTPUT_FAILED` | Check permissions, file locks and publication error details. |
| `INTERNAL_ERROR` | Keep a minimal reproduction, version and command. Stop delivery. |

### DOCX structure

| Code | Meaning and remedy |
| --- | --- |
| `DOCX_READ_FAILED` | Check for corruption. Unreadable documents have empty evidence. |
| `DOCX_ATTRIBUTE_INVALID`, `DOCX_RELATIONSHIP_INVALID` | Use part path, style ID and attribute name to inspect numbers, enumerations and relationships. Audit isolates damaged attributes in memory and leaves the original intact. Rebuild before delivery. |
| `DOCX_IMAGE_INVALID`, `DOCX_IMAGE_MISSING`, `DOCX_IMAGE_SIZE_INVALID` | Check embedded image decoding, relationship IDs and dimensions. |
| `DOCX_IMAGE_UNVERIFIED` | Embed external pictures, convert unverified vector images and rebuild. |
| `DOCX_LINK_MISSING`, `DOCX_LINK_UNRESOLVED` | Check hyperlink targets, relationships and internal anchors. |
| `DOCX_BOOKMARK_DUPLICATE`, `DOCX_BOOKMARK_INVALID` | Verify unique bookmark names and paired boundaries. |
| `DOCX_FIELD_INVALID`, `DOCX_FIELD_UNEXPECTED`, `DOCX_REF_UNRESOLVED` | Check field structure, instruction types and REF targets. |
| `DOCX_TABLE_STRUCTURE`, `DOCX_TABLE_SPLIT_VALUE` | Verify table structure, physical cell counts (up to 63 per row) and row splitting properties. |
| `DOCX_FRONT_SECTION`, `DOCX_BODY_START_MISSING`, `DOCX_BODY_PAGINATION` | Check front sections, body start and initial page number. |
| `DOCX_TOC_MISSING`, `DOCX_PROFILE_MISSING`, `DOCX_PROFILE_MISMATCH` | Check the TOC field and layout fingerprint. Rebuild with the correct layout. |

### Source comparison

| Code | Meaning and remedy |
| --- | --- |
| `DOCX_SOURCE_TITLE`, `DOCX_SOURCE_OUTLINE`, `DOCX_SOURCE_HEADING_TARGET` | Compare opening titles, outline levels and heading bookmarks. |
| `DOCX_SOURCE_CHAPTER_EMPTY`, `DOCX_SOURCE_CHAPTER_MISSING` | Check for empty or missing chapters and restore boundaries. |
| `DOCX_SOURCE_CHAPTER_ORDER`, `DOCX_SOURCE_CHAPTER_REGION` | Check manifest order and front and body ranges. |
| `DOCX_SOURCE_CHAPTER_CONTENT`, `DOCX_SOURCE_CONTENT_OUTSIDE_CHAPTER` | Check block order and additions outside chapters. Transfer intended edits to source. |
| `DOCX_SOURCE_UNSUPPORTED_CONTENT` | Inspect the reported node for external imports, content controls wrapping body text, special symbols or embedded objects. Preserve required material in source and rebuild. |
| `DOCX_SOURCE_LINK_TARGET`, `DOCX_SOURCE_BOOKMARK_MISSING` | Check link targets and missing bookmarks. |
| `DOCX_SOURCE_REF_EXTRA`, `DOCX_SOURCE_REF_MISSING`, `DOCX_SOURCE_REF_ORDER` | Compare body REF counts and order individually. |
| `DOCX_REFERENCE_NUMBERING` | Verify bibliography numbering, list starts, bookmarks and paragraph number switches in body REF fields. Rebuild older files from Markdown. |
| `DOCX_SOURCE_SEQUENCE_COUNT`, `DOCX_SOURCE_SEQUENCE_TARGET` | Verify SEQ types, counts and target bookmark spans. |

### Desktop layout

| Code | Meaning and remedy |
| --- | --- |
| `DOCX_WORD_REQUIRED` | Review the Word skip reason, restore desktop access and rerun strict checks. |
| `WORD_COVER_PAGES` | Compare section counts in sections and word_layout.section_start_pages. Verify the first sections start on physical pages 1 and 2. Check overflow, blank pages and break types. |
| `WORD_TOTAL_PAGES`, `WORD_BLANK_PAGE`, `WORD_SPARSE_PAGE` | Check total pages, blank body pages and sparse page warnings. |
| `WORD_SECTION_MISSING`, `WORD_SECTION_PAGES`, `WORD_PARAGRAPH_LINES` | Verify configured headings, section page counts and narrative paragraph line counts. |
| `WORD_HEADING_COUNT`, `WORD_HEADING_NUMBER`, `WORD_HEADING_NOT_PAGE_START` | Check heading counts, automatic numbering and new-page requirements. |
| `WORD_TABLE_COUNT`, `WORD_TABLE_SPLIT` | Check table counts and page splits. |
| `WORD_CAPTION_SOURCE_MISSING`, `WORD_CAPTION_SPLIT` | Inspect source markers and verify that captions share a page with their objects. |
| `WORD_PAGE_FIELD_MISSING`, `WORD_TOC_NOT_UPDATED` | Inspect page fields and refresh the entire TOC. |
| `WORD_TOC_COUNT`, `WORD_TOC_ENTRY` | Compare expected entries, eligible headings measured by Word and actual TOC entries. Verify heading numbers and printed page numbers. |

## Rebuilding delivered reports

Distinguish generated, refreshed and submitted copies from the PDF. Follow the manifest to actual chapters and images. Check whether older scripts changed numbering, TOC, captions or cover. Confirm final styles against the submitted copy. Locate manual changes with a source audit. Record cover replacements, text edits and illustration changes separately. Preserve historical files unless replacement is approved. Record chapter starts and final PDF length because DOCX page metadata can be stale. Report threshold violations and confirm requirements.

### Pagination review

1. Fix the sources, tool version, fonts, Word version and print settings. Preserve original manifest and output. Work on copies. Check resolved settings with `check --show-profile --format json`, refresh the copy and run a strict audit.
2. Compare `pages`, `body_start_page`, `headings` and `toc_entries` in `evidence.word_layout`. Check the body start, then locate the first chapter that moved. If chapters start on new pages, inspect the preceding chapter's end. Compare total length for the last chapter. Distinguish TOC display numbers from physical pages.
3. Review sections, breaks, spacing, image heights, split tables and captions. Check `keep_together` in `[body]`. It may move whole paragraphs, including those inheriting the setting, to the next page. Change one variable at a time in a temporary layout, rebuild, refresh and record page shifts. Verify content and appearance even after page counts match.
4. Report source agreement, Word results, historical differences and outstanding checks separately. For `WORD_TOTAL_PAGES`, report measured length and project bounds. Revise content or layout first. Change constraints only if requirements change.

`audit` reports explicitly set `keep_together`, `keep_with_next` and `page_break_before` in `evidence.styles`. Absent properties may be inherited. Verify direct formatting and actual pagination in the document.

## Word times out or fails to start

`refresh`, `audit --word` and `audit --require-word` accept `--word-timeout SECONDS`. The default is 90 seconds. Choose a positive value up to 86400 based on actual refresh times. Shutdown may take five more seconds. A blocked COM call may leave Word running. Inspect dialogs and the reported staging directory before taking action. Avoid terminating all Word processes.

### Restricted Windows workspaces

Low-integrity processes may lack permission to `build` in ordinary user directories. For `OUTPUT_PERMISSION`, check destination permissions and file locks, choose a writable directory or rebuild in a regular user session.

Refresh and pagination check process integrity before starting Word. `Low integrity process` means `skipped` without launching Word. Check `Get-Command agentdocxkit` in a regular terminal. A restricted `.venv` launcher may still start low-integrity children. Inspect `icacls .` and `icacls .\.venv\Scripts\python.exe` for Low Mandatory Level.

Use a normal CLI installation outside the workspace in an authorized desktop session. Build trusted local sources only. Write drafts and refreshed copies directly to the user's chosen regular document directory. Sources and assets may remain in the project. Repeat the full workflow and verify strict status. If unavailable, report pagination as unverified. Avoid automatic elevation or permission changes.

If Word flags an Internet origin, run `Get-Item -LiteralPath .\draft.docx -Stream *` separately on the original and copy in Windows PowerShell. Inspect `Zone.Identifier` with `Get-Content -LiteralPath .\draft.docx -Stream Zone.Identifier` if present. Equal main-file hashes may have different origin markers. Record Protected View and work-file errors separately. Keep blocking, trusted locations and security protections unchanged.

## File properties and resources

Builds retain only the source title, when available, and layout fingerprint in core properties. They omit template authors, old timestamps, preview thumbnails and unmeasured statistics such as page count. Word may add current user, modification time, application name and statistics on save. For anonymous delivery, inspect final properties. Preserve the build `identifier` for `audit --source`. Rebuild if it is missing or has an unexpected prefix.

New documents use Word compatibility mode 15. Rebuilding mode 14 documents may change wrapping in mixed-script paragraphs. Repeat layout checks and review borderline line counts, split tables, heading breaks and TOC page numbers. Install required fonts on the acceptance machine.

Process only trusted local projects and documents. Check external resources before running because manifests, layouts and images allow absolute paths and `../`. Prefer project-relative paths for archives. Verify local links in the delivery environment. External link availability checks are limited. Large DOCX extraction and very long tables have no uniform resource cap.

## Audit scope

`audit --source` uses chapter bookmarks to verify content, order and heading style levels. It checks top-level paragraphs and tables outside chapters. Generated titles, covers and TOCs occupy separate ranges. Empty paragraphs, standalone page breaks and section breaks are allowed. Keep the body start bookmark whenever body content exists.

Source comparison rejects `w:altChunk` in the body tree and verifies bibliography heading roles, explicit paragraph and style outline levels, cover title order and TOC heading. Drafts may show a TOC update prompt. After refresh, field result boundaries, entry order and levels guide title and equation checks. Word may flatten TOC equations into math characters. These copies are excluded from body equation counts. Body equation structure remains checked. Generated cover checks include labels, prefilled values and logo content. Re-encoded logos pass if every frame has identical pixels. Review style inheritance, exact TOC cache text and manually completed fields yourself. External covers use the [manifest](project.md#external-docx-cover) for static content, headers and footers. Rebuild after editing the source cover. Other sections' header and footer text, footnotes, endnotes and comments are outside text comparison. Word may interchange `ℓ` and `l` on save. The audit treats them as equivalent, so review meaningful distinctions manually.

Compare the original build with the refreshed copy to identify when a discrepancy first appeared.

- `DOCX_SOURCE_SEQUENCE_TARGET` or `DOCX_SOURCE_HEADING_TARGET` indicates a misplaced bookmark. Preserve the original, rebuild and recheck references and navigation.
- `DOCX_LINK_MISSING` means a missing destination. `DOCX_SOURCE_LINK_TARGET` indicates a different destination or order. Word may save internal links as HYPERLINK fields or separate external URLs from fragments.
- `DOCX_FIELD_UNEXPECTED` flags an unexpected body field. Avoid refreshing fields of unknown origin. Keep the enabled native TOC after front chapters and before body text. Header and footer TOCs cannot replace it. Nested page references are allowed.
- Equation checks preserve argument nesting, operators, accents and delimiters while allowing Word to split text and omit default properties. Verify mathematical correctness separately.
- For `DOCX_BODY_PAGINATION` check starting numbers, different first and odd/even pages and footer inheritance. When body page numbers are required, Word checks active footer variants per section for PAGE fields. Missing fields produce `WORD_PAGE_FIELD_MISSING`. Check for hidden or obscured numbers manually.

With or without `--source`, `audit` checks explicit header and footer relationships per section. Broken links or incorrect relationship types in readable documents produce `DOCX_RELATIONSHIP_INVALID`, exit 2 and retain structural evidence. Omitted references may inherit the corresponding header or footer from the preceding section.

Body comparison preserves word spacing. Code retains indentation and line breaks. Word compression or re-encoding may change image digests. Rebuild and investigate changes. Layout checks cover enabled rules only. For full OOXML validation, separately record the SDK version, target version and results.
