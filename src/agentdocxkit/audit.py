"""Read layout and reference evidence directly from an AgentDocxKit DOCX."""

import re
import zlib
from dataclasses import asdict, replace
from pathlib import Path
from zipfile import BadZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.ns import qn
from lxml.etree import LxmlError

from .audit_content import compare_chapters
from .audit_cover import compare_cover
from .audit_fields import compare_fields, inspect_stories
from .audit_layout import audit_layout, inspect_sections, style_evidence
from .audit_package import inspect_tables
from .diagnostics import Diagnostic, Location
from .pipeline import prepare
from .project import LayoutChecks
from .results import AuditEvidence, AuditResult, ObjectCounts
from .style_names import CODE, CODE_TABLE_STYLE
from .validate import ReadyDocument
from .word_layout import WORD_TIMEOUT
from .word_xml import PROFILE_PREFIX

_STORY_TYPES = {CONTENT_TYPE.WML_HEADER, CONTENT_TYPE.WML_FOOTER}


def validate_audit_options(source: Path | None, profile: Path | None) -> None:
    if profile is not None and source is None:
        raise ValueError("audit --profile 须与 --source 一起使用")


def audit_document(
    path: Path,
    *,
    source: Path | None = None,
    profile: Path | None = None,
    word: bool = False,
    require_word: bool = False,
    word_timeout: float = WORD_TIMEOUT,
) -> AuditResult:
    validate_audit_options(source, profile)
    location = Location(path.absolute())
    ready = None
    source_diagnostics: tuple[Diagnostic, ...] = ()
    if source is not None:
        prepared, ready = prepare(source, profile=profile)
        source_diagnostics = prepared.diagnostics
        if ready is None:
            return AuditResult(location.path, None, source_diagnostics, prepared.status)
    try:
        document = Document(str(path))
    except (
        OSError,
        BadZipFile,
        PackageNotFoundError,
        LxmlError,
        KeyError,
        ValueError,
        RuntimeError,
        zlib.error,
        EOFError,
    ) as error:
        issue = Diagnostic(location, f"无法读取 DOCX：{error}", "DOCX_READ_FAILED")
        return AuditResult(location.path, None, (*source_diagnostics, issue), 1)
    evidence, diagnostics = _inspect(document, location, ready)
    if ready is not None:
        identifier = document.core_properties.identifier or ""
        built = identifier.removeprefix(PROFILE_PREFIX) if identifier.startswith(PROFILE_PREFIX) else None
        evidence["profile"] = {
            "path": str(prepared.profile) if prepared.profile else None,
            "fingerprint": ready.profile_fingerprint,
            "build_fingerprint": built,
        }
        if built is None and require_word:
            diagnostics.append(Diagnostic(location, "正式验收缺少构建版式指纹，请从源稿重建", "DOCX_PROFILE_MISSING"))
        if built is not None and built != ready.profile_fingerprint:
            diagnostics.append(
                Diagnostic(
                    location,
                    "审计版式或外部封面与构建时不同",
                    "DOCX_PROFILE_MISMATCH",
                    "请核对清单或传入构建时的 --profile，版式或封面修改后须重建",
                )
            )
    evidence["structure_status"] = "failed" if diagnostics else "passed"
    if require_word:
        source_diagnostics = tuple(
            replace(d, severity="error") if d.code == "FIGURE_PLACEHOLDER" else d for d in source_diagnostics
        )
    if word or require_word:
        layout = audit_layout(location.path, ready, evidence, word_timeout)
        evidence["word_layout"] = layout
        if require_word and layout["status"] == "skipped":
            diagnostics.append(Diagnostic(location, layout["reason"], "DOCX_WORD_REQUIRED"))
    issues = (*source_diagnostics, *diagnostics)
    return AuditResult(location.path, evidence, issues, _audit_status(evidence, issues))


def _audit_status(evidence: AuditEvidence, issues: tuple[Diagnostic, ...]) -> int:
    """A known rejection takes precedence over Word execution errors."""
    layout = evidence.get("word_layout")
    if any(issue.severity == "error" for issue in issues) or (layout and layout["status"] == "failed"):
        return 2
    return 1 if layout and layout["status"] == "error" else 0


def _invalid_attributes(part, location):
    # Isolate malformed values in the private read-only audit copy before
    # python-docx descriptors coerce them. Never save this document.
    numeric = {
        "spacing": "line before after beforeLines afterLines",
        "pgNumType": "start",
        "pgSz": "w h",
        "pgMar": "left right top bottom header footer gutter",
        "gridSpan": "val",
        "gridBefore": "val",
        "gridAfter": "val",
    }
    for tag, names in numeric.items():
        for index, element in enumerate(part.element.iter(qn("w:" + tag)), 1):
            for key in names.split() + (["lineRule"] if tag == "spacing" else []):
                attr = qn("w:" + key)
                value = element.get(attr)
                if value is None and tag not in ("gridSpan", "gridBefore", "gridAfter"):
                    continue
                if key == "lineRule":
                    valid = value in ("auto", "exact", "atLeast")
                else:
                    valid = bool(re.fullmatch(r"[+-]?[0-9]{1,10}", value or ""))
                    if valid and tag == "gridSpan":
                        valid = 1 <= int(value) <= 2147483647
                if not valid:
                    yield Diagnostic(
                        location,
                        f"{part.partname} {tag}[{index}].{key} 无效：{str(value)[:64]}",
                        "DOCX_ATTRIBUTE_INVALID",
                    )
                    if tag in ("gridSpan", "gridBefore", "gridAfter"):
                        element.set(attr, "1" if tag == "gridSpan" else "0")
                    else:
                        del element.attrib[attr]


def _inspect(document, location: Location, ready: ReadyDocument | None) -> tuple[AuditEvidence, list[Diagnostic]]:
    stories = [document.part]
    stories.extend(part for part in document.part.package.parts if part.content_type in _STORY_TYPES)
    diagnostics = []
    for part in [*stories, document.part._styles_part]:
        diagnostics.extend(_invalid_attributes(part, location))
    index, issues = inspect_stories(document, stories, location)
    diagnostics.extend(issues)
    for part in stories:
        for issue in inspect_tables(part.element.iter(qn("w:tbl")), location):
            diagnostics.append(replace(issue, message=f"{part.partname} {issue.message}"))
    cover_count = 0
    if ready and ready.resources.cover_docx:
        cover_count, issues = compare_cover(document, ready, index)
        diagnostics.extend(issues)
    code_style_id = document.styles[CODE_TABLE_STYLE].style_id if CODE_TABLE_STYLE in document.styles else None
    sections, issues = inspect_sections(document, location, ready, index)
    diagnostics.extend(issues)
    evidence: AuditEvidence = {
        "layout_checks": asdict(ready.layout_checks if ready else LayoutChecks()),
        "structure_status": "passed",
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
        "objects": _object_counts(document, cover_count, code_style_id),
        "source_checked": ready is not None,
    }
    if ready is not None:
        counts, field_issues = compare_fields(ready, document, index, location)
        chapter_counts, chapter_issues = compare_chapters(ready, document, index, code_style_id, cover_count)
        evidence["source_comparison"] = {**counts, **chapter_counts}
        if ready.resources.cover_docx:
            evidence["source_comparison"]["cover_blocks_checked"] = max(0, cover_count - 1)
        diagnostics.extend(field_issues)
        diagnostics.extend(chapter_issues)
    return evidence, diagnostics


def _object_counts(document, cover_count, code_style_id) -> ObjectCounts:
    body = document.element.body
    report = [body]
    if cover_count:
        boundary = body.inner_content_elements[cover_count - 1]
        report = body[body.index(boundary) + 1 :]
    tables = [t for block in report for t in block.iter(qn("w:tbl"))]
    code_tables = sum(1 for t in tables if code_style_id and t.xpath("./w:tblPr/w:tblStyle/@w:val") == [code_style_id])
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
        "images": sum(1 for b in report for _ in b.iter(qn("pic:pic"))),
        "tables": len(tables) - code_tables,
        "equations": sum(1 for b in report for _ in b.iter(qn("m:oMath"))),
        "code_blocks": code_tables + standalone,
    }
