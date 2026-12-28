# AgentDocxKit architecture

The CLI and Skill ship in one wheel. A standalone Windows manager handles installation, upgrades, recovery and rollback independently of document generation and auditing.

## Document flow

```text
Markdown + TOML -> source -> preparation -> ReadyDocument -> rendering -> atomic DOCX write
                                  |              |
                                  v              +-> expected content for source audits
                          diagnostics and hints

DOCX -> inspection -> structure, bookmarks and fields --+
DOCX -> word -> pagination and TOC page numbers --------+-> audit -> findings and exit status
Optional source -> expected content -------------------+

DOCX -> word -> staged copy -> update fields and save -> validate response -> publish copy
```

Check, build and source audits share [preparation](../src/agentdocxkit/preparation/document.py). The command-line layout takes precedence over the manifest and then built-in defaults. The parser returns one `Chapter` at a time. The project loader assembles a `Manuscript` in manifest order. Only the first chapter can supply a title and subtitle. Chapters retain their paths and positions even when empty or missing. Report local errors in readable chapters immediately and defer global reference checks until the manuscript is complete.

[Semantic analysis](../src/agentdocxkit/preparation/validation.py) collects resource requests. [Resource preparation](../src/agentdocxkit/preparation/resources.py) handles images, equations and external covers per document. References pass through read-only mappings and tuples. Image and equation indexes are also read-only. Copy underlying XML objects before editing them.

[ReadyDocument](../src/agentdocxkit/preparation/__init__.py) requires all necessary resources, a layout fingerprint and no errors. Rendering and inspection consume this contract independently of parsing and preparation. Warnings may remain. Image placeholders allow draft generation but block strict delivery. Before writing, check resolved paths for the manifest, chapters, layout, images, logo and external cover. Stage files in the destination directory and replace atomically.

### Inspection and failure boundaries

Each chapter owns its Markdown link positions and rejected URLs. Rendering and source comparison share the precedence of quote, list and ordinary paragraphs. Inspection resolves actual style IDs and numbering from the delivered file.

The external cover comparison returns the validated section break and a count excluding that break. Inspection scans all subsequent body children for objects and unsupported content. Only direct paragraphs and tables define chapter ranges. An unverified cover leaves whole-body object counts intact and disables residual chapter checks. Story positions remain document-relative. Header and footer bookmarks participate in global uniqueness checks.

The Word adapter checks protocol v3 before publication. Physical pages must fit the document, while displayed page numbers may restart or use an offset. Package decoding, lazy XML access and cover import handle their own input errors. Unexpected renderer and inspection faults reach the CLI as `INTERNAL_ERROR`. Staging cleanup runs even when an exception propagates.

## Where to make changes

| Change | Implementation | Verification |
| --- | --- | --- |
| Layout option | `domain/layout.py` for types and constraints, `source/profiles.py` for parsing, `layouts/default.toml` for defaults | Reference docs, limits, defaults and overrides |
| Numbered object | `domain/model.py`, `domain/numbered.py`, `domain/semantics.py` | Source IDs, visible numbers, fields and Word selection lists |
| Styles or output | `rendering/` uses style, image and XML operations in `ooxml/` | Compare valid output and independently modified files |
| Structure or references | `inspection/document.py` combines field, chapter, cover and section evidence | Alter only a DOCX REF and verify source locations |
| Pagination rule | `domain/project.py` defines constraints, `word/` collects evidence, `inspection/pagination.py` evaluates it | Boundary cases and desktop Word |
| CLI or output | `cli.py`, `results.py`, `presentation.py` and Skill | Text, JSON, exit codes and isolated installation |

`pipeline.py` and `audit.py` coordinate operations and share preparation and OOXML conventions. Inspection reads the actual file. Rendering and inspection never import one another. Verify shared rules with independent expectations or deliberately modified documents. [Architecture tests](../tests/test_architecture.py) check static cycles, external dependencies in the domain layer and dependency direction across preparation, rendering and inspection.

## Stable interfaces

- External projects integrate through the CLI and JSON. Python modules are internal.
- Source audits compare structure, content and the build layout fingerprint. Rebuild if the fingerprint is missing or has an unexpected prefix. Without source, only evidence in the DOCX is available.
- Install Python and PowerShell resources together. In internal protocol v3 Word measures page counts and Python evaluates limits.
- [Release checks](../scripts/check_release.py) verify the source archive, both wheel build paths, isolated installation and managed Windows deployment. Official releases require desktop Word. See [development and testing](../README.md#development-and-testing).
