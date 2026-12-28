"""Inspect the actual DOCX package independently of the writer."""

from dataclasses import asdict, replace

from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE
from docx.oxml.ns import qn

from agentdocxkit.diagnostics import Diagnostic, Location
from agentdocxkit.domain.conventions import PROFILE_PREFIX
from agentdocxkit.domain.project import LayoutChecks
from agentdocxkit.inspection.content import ReportView, compare_chapters
from agentdocxkit.inspection.cover import compare_cover
from agentdocxkit.inspection.fields import compare_fields, inspect_stories
from agentdocxkit.inspection.sections import inspect_sections, style_evidence
from agentdocxkit.ooxml.package import inspect_attributes, inspect_tables, is_code_table, picture_blips
from agentdocxkit.ooxml.style_names import CODE, CODE_TABLE_STYLE
from agentdocxkit.preparation import ReadyDocument
from agentdocxkit.results import AuditEvidence, ObjectCounts, ProfileEvidence

_STORY_TYPES = {CONTENT_TYPE.WML_HEADER, CONTENT_TYPE.WML_FOOTER}


def inspect_document(
    document, location: Location, ready: ReadyDocument | None
) -> tuple[AuditEvidence, list[Diagnostic]]:
    stories = [document.part]
    stories.extend(part for part in document.part.package.parts if part.content_type in _STORY_TYPES)
    diagnostics = []
    for part in [*stories, document.part._styles_part]:
        diagnostics.extend(inspect_attributes(part, location, repair=True))
    index, issues = inspect_stories(document, stories, location)
    diagnostics.extend(issues)
    for part in stories:
        for issue in inspect_tables(part.element.iter(qn("w:tbl")), location):
            diagnostics.append(replace(issue, message=f"{part.partname} {issue.message}"))
    cover = None
    if ready and ready.resources.cover_docx:
        cover, issues = compare_cover(document, ready, index)
        diagnostics.extend(issues)
    body = document.element.body
    roots = tuple(cover[0].itersiblings()) if cover else tuple(body)
    report = ReportView(
        roots,
        tuple(e for e in roots if e.tag in (qn("w:p"), qn("w:tbl"))),
        bool(ready and ready.resources.cover_docx and cover is None),
    )
    code_style_id = document.styles[CODE_TABLE_STYLE].style_id if CODE_TABLE_STYLE in document.styles else None
    sections, issues = inspect_sections(document, location, ready, index)
    diagnostics.extend(issues)
    if ready is not None:
        counts, field_issues = compare_fields(ready, document, index, location)
        chapter_counts, chapter_issues = compare_chapters(ready, document, index, code_style_id, report)
        comparison = {**counts, **chapter_counts}
        if ready.resources.cover_docx:
            comparison["cover_blocks_checked"] = cover[1] if cover else 0
        diagnostics.extend(field_issues)
        diagnostics.extend(chapter_issues)
        profile = _compare_profile(document, ready, location, diagnostics)

    evidence: AuditEvidence = {
        "layout_checks": asdict(ready.layout_checks if ready else LayoutChecks()),
        "structure_status": "failed" if diagnostics else "passed",
        "sections": sections,
        "styles": {
            name: style_evidence(style)
            for style in document.styles
            if style.type == WD_STYLE_TYPE.PARAGRAPH
            and (name := style.name)
            and (name in {"Normal", "Title", "Subtitle", "Footer"} or name.startswith(("Heading ", "ADK ")))
        },
        "fields": index.fields,
        "sequences": index.sequences,
        "bookmark_count": index.bookmark_count,
        "objects": _object_counts(document, report.roots, code_style_id, index),
        "source_checked": ready is not None,
    }
    if ready is not None:
        evidence["source_comparison"] = comparison
        evidence["profile"] = profile
    return evidence, diagnostics


def _compare_profile(
    document, ready: ReadyDocument, location: Location, diagnostics: list[Diagnostic]
) -> ProfileEvidence:
    identifier = document.core_properties.identifier or ""
    built = identifier.removeprefix(PROFILE_PREFIX) if identifier.startswith(PROFILE_PREFIX) else None
    profile: ProfileEvidence = {
        "path": str(ready.profile_path) if ready.profile_path else None,
        "fingerprint": ready.profile_fingerprint,
        "build_fingerprint": built,
    }
    if built is None:
        diagnostics.append(
            Diagnostic(location, "Missing build layout fingerprint. Rebuild from source.", "DOCX_PROFILE_MISSING")
        )
    elif built != ready.profile_fingerprint:
        diagnostics.append(
            Diagnostic(
                location,
                "Layout or external cover differs from the build",
                "DOCX_PROFILE_MISMATCH",
                "Check the manifest or supply the original --profile. Rebuild after layout or cover changes.",
            )
        )
    return profile


def _object_counts(document, report, code_style_id, index) -> ObjectCounts:
    tables = [t for block in report for t in block.iter(qn("w:tbl"))]
    code_tables = sum(1 for t in tables if is_code_table(t, code_style_id))
    # Standalone code paragraphs in imported files can have arbitrary style IDs.
    standalone = 0
    if CODE in document.styles:
        style_id = document.styles[CODE].style_id
        standalone = sum(
            1
            for block in report
            for style in block.iter(qn("w:pStyle"))
            if style.get(qn("w:val")) == style_id and next(style.iterancestors(qn("w:tbl")), None) is None
        )
    return {
        "images": sum(1 for b in report for _ in picture_blips(b)),
        "tables": len(tables) - code_tables,
        "equations": sum(1 for b in report for eq in b.iter(qn("m:oMath")) if not index.in_toc(index.positions[eq])),
        "code_blocks": code_tables + standalone,
    }
