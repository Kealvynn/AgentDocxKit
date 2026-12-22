"""Read layout and reference evidence directly from an AgentDocxKit DOCX."""

import re
import zlib
from bisect import bisect_right
from collections import Counter, defaultdict
from dataclasses import asdict, dataclass, replace
from itertools import zip_longest
from pathlib import Path
from typing import Literal, NotRequired, TypedDict
from zipfile import BadZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.exceptions import PackageNotFoundError
from docx.opc.part import Part
from docx.oxml.ns import qn
from lxml.etree import LxmlError

from .audit_content import compare_chapters
from .audit_package import inspect_relationships, inspect_tables
from .diagnostics import Diagnostic, Location
from .model import Figure, Heading, Table
from .numbered import NUMBERED_BLOCKS
from .pipeline import prepare
from .project import LayoutChecks
from .style_names import CODE, CODE_TABLE_STYLE, REFERENCES_HEADING
from .validate import ReadyDocument
from .word_layout import WORD_TIMEOUT, LayoutResult, WordIssue, WordLayout, inspect_layout
from .word_xml import BODY_BOOKMARK, PROFILE_PREFIX, SOURCE_PATTERN, bookmark_name

_FIELD_TOKENS = re.compile(r'"([^"]+)"|(\S+)')
_STORY_TYPES = {CONTENT_TYPE.WML_HEADER, CONTENT_TYPE.WML_FOOTER}


class ProfileEvidence(TypedDict):
    path: str | None
    fingerprint: str
    build_fingerprint: str | None


class ObjectCounts(TypedDict):
    images: int
    tables: int
    equations: int
    code_blocks: int


class AuditEvidence(TypedDict):
    sections: list[dict[str, float]]
    styles: dict[str, dict[str, str | float | bool | None]]
    fields: dict[str, int]
    sequences: dict[str, int]
    bookmark_count: int
    objects: ObjectCounts
    structure_status: Literal["passed", "failed"]
    source_comparison: NotRequired[dict[str, int | str]]
    profile: NotRequired[ProfileEvidence]
    layout_checks: dict[str, object]
    word_layout: NotRequired[LayoutResult]


@dataclass(frozen=True)
class AuditResult:
    input: Path
    evidence: AuditEvidence | None
    diagnostics: tuple[Diagnostic, ...]
    status: int


@dataclass(frozen=True)
class Bookmark:
    name: str
    start: int
    end: int


@dataclass(frozen=True)
class Field:
    kind: str
    target: str | None
    start: int
    end: int | None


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
        # Read fingerprints in documents built before the 0.6 rename.
        prefixes = (PROFILE_PREFIX, "urn:agentdockit:profile:sha256:")
        built = next((identifier[len(prefix) :] for prefix in prefixes if identifier.startswith(prefix)), None)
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
                    "审计版式与构建时不同",
                    "DOCX_PROFILE_MISMATCH",
                    "请核对清单或传入构建时的 --profile，版式修改后须重建",
                )
            )
    status = 2 if diagnostics else 0
    if diagnostics:
        evidence["structure_status"] = "failed"
    if require_word:
        source_diagnostics = tuple(
            replace(d, severity="error") if d.code == "FIGURE_PLACEHOLDER" else d for d in source_diagnostics
        )
        if any(d.severity == "error" for d in source_diagnostics):
            status = 2
    if word or require_word:
        layout = _audit_layout(location.path, ready, evidence, word_timeout)
        evidence["word_layout"] = layout
        if require_word and layout["status"] == "skipped":
            diagnostics.append(Diagnostic(location, layout["reason"], "DOCX_WORD_REQUIRED"))
        if layout["status"] == "failed" or (require_word and layout["status"] == "skipped"):
            status = status or 2
        elif layout["status"] == "error":
            status = status or 1
    return AuditResult(location.path, evidence, (*source_diagnostics, *diagnostics), status)


def _audit_layout(
    path: Path, ready: ReadyDocument | None, evidence: AuditEvidence, word_timeout: float
) -> LayoutResult:
    front = (
        evidence["fields"].get("TOC")
        or any(name.startswith(("ADK Cover ", "ADK Front ")) for name in evidence["styles"])
        or (ready and ready.manuscript.front_count)
    )
    checks = ready.layout_checks if ready else LayoutChecks()
    layout = inspect_layout(
        path,
        checks,
        front_matter=bool(front),
        page_numbers=bool(ready and ready.profile.footer.page_numbers),
        timeout=word_timeout,
    )
    if layout["status"] == "passed" or layout["status"] == "failed":
        if ready is not None:
            _verify_heading_numbers(layout, ready)
        if ready is not None and ready.profile.contents.enabled:
            _verify_toc(layout, ready)
        if checks.table_splits and ready:
            expected = sum(
                isinstance(block, Table) for chapter in ready.manuscript.body_chapters for block in chapter.blocks
            )
            if layout["tables_checked"] != expected:
                layout["issues"].append(
                    {"code": "WORD_TABLE_COUNT", "expected": expected, "actual": layout["tables_checked"]}
                )
        if checks.captions_same_page:
            expected = sum(evidence["sequences"].get(NUMBERED_BLOCKS[kind].sequence, 0) for kind in (Figure, Table))
            checked = layout["captions_checked"]
            if checked < expected:
                layout["issues"].append(
                    {"code": "WORD_CAPTION_SOURCE_MISSING", "expected": expected, "actual": checked}
                )
        if ready is not None:
            _locate_word_issues(layout["issues"], ready.manuscript.sources)
        if any(issue.get("severity") != "warning" for issue in layout["issues"]):
            layout["status"] = "failed"
    return layout


def _verify_heading_numbers(layout: WordLayout, ready: ReadyDocument) -> None:
    expected = [
        block for chapter in ready.manuscript.body_chapters for block in chapter.blocks if isinstance(block, Heading)
    ]
    actual = [h for h in layout["headings"] if h["style"] != REFERENCES_HEADING]
    if len(expected) != len(actual):
        layout["issues"].append({"code": "WORD_HEADING_COUNT", "expected": len(expected), "actual": len(actual)})
        return
    for block, entry in zip(expected, actual, strict=True):
        numbered = ready.profile.headings.numbering != "none" and block.number
        if numbered != bool((entry["number"] or "").strip()):
            layout["issues"].append(
                {
                    "code": "WORD_HEADING_NUMBER",
                    "heading": entry["title"],
                    "page": entry["page"],
                    "display_page": entry["display_page"],
                    "source": entry.get("source"),
                    "expected": int(numbered),
                    "actual": int(not numbered),
                }
            )


def _verify_toc(layout: WordLayout, ready: ReadyDocument) -> None:
    contents = ready.profile.contents
    wanted = [
        heading
        for heading in (*layout["front_headings"], *layout["headings"])
        if (
            (heading["toc"] and contents.first_level <= heading["level"] <= contents.last_level)
            or (heading["style"] == REFERENCES_HEADING and ready.profile.references.toc_level)
        )
    ]
    actual = layout["toc_entries"]
    if len(actual) != len(wanted):
        layout["issues"].append({"code": "WORD_TOC_COUNT", "expected": len(wanted), "actual": len(actual)})
    for entry, heading in zip(actual, wanted, strict=False):
        title = "".join(((heading["number"] or "") + heading["title"]).split())
        if "".join(entry["text"].split()) != title or entry["display_page"] != heading["display_page"]:
            layout["issues"].append(
                {
                    "code": "WORD_TOC_ENTRY",
                    "heading": heading["title"],
                    "page": heading["page"],
                    "display_page": heading["display_page"],
                    "source": heading.get("source"),
                    "expected": heading["display_page"],
                    "actual": entry["display_page"],
                }
            )


def _locate_word_issues(issues: list[WordIssue], sources: tuple[Path, ...]) -> None:
    for issue in issues:
        anchor = issue.pop("source", None)
        match = re.fullmatch(SOURCE_PATTERN, anchor or "")
        if match and int(match[1]) < len(sources):
            issue["path"] = str(sources[int(match[1])])
            issue["line"] = int(match[2])


def _invalid_attributes(part, location):
    # Isolate malformed values in the private read-only audit copy before
    # python-docx descriptors coerce them. Never save this document.
    numeric = {
        "spacing": "line before after beforeLines afterLines",
        "pgNumType": "start",
        "pgSz": "w h",
        "pgMar": "left right top bottom header footer gutter",
        "gridSpan": "val",
    }
    for tag, names in numeric.items():
        for index, element in enumerate(part.element.iter(qn("w:" + tag)), 1):
            for key in names.split() + (["lineRule"] if tag == "spacing" else []):
                attr = qn("w:" + key)
                value = element.get(attr)
                if value is None and tag != "gridSpan":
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
                    if tag == "gridSpan":
                        element.set(attr, "1")
                    else:
                        del element.attrib[attr]


def _inspect(document, location: Location, ready: ReadyDocument | None) -> tuple[AuditEvidence, list[Diagnostic]]:
    body = document.element
    stories = [document.part]
    stories.extend(part for part in document.part.package.parts if part.content_type in _STORY_TYPES)
    diagnostics = []
    for part in [*stories, document.part._styles_part]:
        diagnostics.extend(_invalid_attributes(part, location))
    images = {}
    decoded: dict[Part, bytes | None] = {}
    names: Counter[str] = Counter()
    fields: Counter[str] = Counter()
    sequences: Counter[str] = Counter()
    references = []
    anchors = []
    body_bookmarks = {}
    body_fields = []
    page_parts = set()
    for part in stories:
        name, root = str(part.partname), part.element
        linked, issues = inspect_relationships(part, location, decoded)
        diagnostics.extend(issues)
        if root is body:
            images = linked
        positions = {element: index for index, element in enumerate(root.iter())}
        bookmarks, bookmark_errors = _bookmarks(root, positions)
        if root is body:
            body_positions = positions
            body_bookmarks = {bookmark.name: bookmark for bookmark in bookmarks}
        names.update(bookmark.name for bookmark in bookmarks)
        if bookmark_errors:
            diagnostics.append(
                Diagnostic(location, f"{name} 有 {bookmark_errors} 处无效的书签边界", "DOCX_BOOKMARK_INVALID")
            )
        instructions, field_errors = _fields(root, positions)
        if root is body:
            body_fields = instructions
        if field_errors:
            diagnostics.append(
                Diagnostic(location, f"{name} 有 {field_errors} 处不完整的 Word 域", "DOCX_FIELD_INVALID")
            )
        for instruction in instructions:
            kind, target = instruction.kind, instruction.target
            fields[kind] += 1
            if kind == "SEQ" and target:
                sequences[target] += 1
            elif kind == "REF":
                references.append((name, target))
            elif kind == "PAGEREF":
                anchors.append((name, target))
            elif kind == "PAGE":
                page_parts.add(name)
        anchors.extend(
            (name, link.get(qn("w:anchor")))
            for link in root.iter(qn("w:hyperlink"))
            if link.get(qn("w:anchor")) and not link.get(qn("r:id"))
        )
    for target, count in sorted(names.items()):
        if count > 1:
            diagnostics.append(Diagnostic(location, f"Word 书签重复：{target}", "DOCX_BOOKMARK_DUPLICATE"))
    for code, links in (("DOCX_REF_UNRESOLVED", references), ("DOCX_LINK_UNRESOLVED", anchors)):
        for name, target in dict.fromkeys(links):
            if not target or names[target.casefold()] != 1:
                diagnostics.append(Diagnostic(location, f"{name} 无法唯一定位书签：{target or '未指定目标'}", code))

    tables = list(body.iter(qn("w:tbl")))
    diagnostics.extend(inspect_tables(tables, location))
    code_style_id = document.styles[CODE_TABLE_STYLE].style_id if CODE_TABLE_STYLE in document.styles else None
    evidence: AuditEvidence = {
        "layout_checks": asdict(ready.layout_checks if ready else LayoutChecks()),
        "structure_status": "passed",
        "sections": [_section(section) for section in document.sections],
        "styles": {
            name: _style(style)
            for style in document.styles
            if style.type == WD_STYLE_TYPE.PARAGRAPH
            and (name := style.name)
            and (name in {"Normal", "Title", "Subtitle", "Footer"} or name.startswith(("Heading ", "ADK ")))
        },
        "fields": dict(sorted(fields.items())),
        "sequences": dict(sorted(sequences.items())),
        "bookmark_count": names.total(),
        "objects": _object_counts(document, tables, code_style_id),
    }
    body_start = body_bookmarks.get(BODY_BOOKMARK.casefold())
    body_index = (
        sum(body_positions[section._sectPr] < body_start.start for section in document.sections)
        if body_start
        else len(document.sections) - 1
    )
    footers, issues = _section_page_fields(document, page_parts, location, body_index)
    diagnostics.extend(issues)
    if ready is not None:
        expected_front = (
            ready.cover is not None
            or ready.profile.contents.enabled
            or any(chapter.blocks for chapter in ready.manuscript.front_chapters)
        )
        if not body_start and any(ch.has_content for ch in ready.manuscript.body_chapters):
            diagnostics.append(Diagnostic(location, "缺少正文起点书签，请从源稿重建", "DOCX_BODY_START_MISSING"))
        if expected_front and (body_index < 1 or any(footers[:body_index])):
            diagnostics.append(Diagnostic(location, "封面和目录须位于不显示页码的独立前置节", "DOCX_FRONT_SECTION"))
        toc = [f for f in body_fields if f.kind == "TOC" and f.end is not None]
        expected_toc = int(ready.profile.contents.enabled)
        if len(toc) != expected_toc or fields["TOC"] != expected_toc:
            diagnostics.append(Diagnostic(location, "正文中的原生目录域数量与版式不符", "DOCX_TOC_MISSING"))
        diagnostics.extend(
            _compare_body_fields_and_links(ready, document, body_fields, body_positions, toc, location, body_bookmarks)
        )
        footer = ready.profile.footer
        if footer.page_numbers and (
            not 0 <= body_index < len(footers)
            or not all(footers[body_index:])
            or (evidence["sections"][body_index].get("start_page") != (footer.start_page or None))
        ):
            diagnostics.append(Diagnostic(location, "成品的正文页码域或起始页码与版式不符", "DOCX_BODY_PAGINATION"))
        actual_refs = [
            target.casefold() for part, target in references if part == str(document.part.partname) and target
        ]
        comparison, issues = _compare_source(ready, location, actual_refs, set(body_bookmarks))
        chapter_counts, chapter_issues = compare_chapters(
            ready, document, body_bookmarks, body_positions, body_start, code_style_id, images, body_fields
        )
        sequence_counts, sequence_issues = _compare_sequences(ready, location, body_bookmarks, body_fields)
        comparison.update(chapter_counts)
        comparison.update(sequence_counts)
        evidence["source_comparison"] = comparison
        diagnostics.extend(issues + chapter_issues + sequence_issues)
    return evidence, diagnostics


def _object_counts(document, tables, code_style_id) -> ObjectCounts:
    body = document.element.body
    table_styles = body.xpath(".//w:tbl/w:tblPr/w:tblStyle/@w:val")
    code_tables = table_styles.count(code_style_id)
    # Standalone code paragraphs in imported files can have arbitrary style IDs.
    standalone = 0
    if CODE in document.styles:
        style_id = document.styles[CODE].style_id
        standalone = body.xpath(".//w:pStyle[not(ancestor::w:tbl)]/@w:val").count(style_id)
    return {
        "images": sum(1 for _ in body.iter(qn("pic:pic"))),
        "tables": len(tables) - code_tables,
        "equations": sum(1 for _ in body.iter(qn("m:oMath"))),
        "code_blocks": code_tables + standalone,
    }


def _section_page_fields(document, page_parts, location, front_count=0):
    # Only omitted references inherit a preceding footer of the same type.
    linked = {}
    sections = []
    issues = []
    for index, section in enumerate(document.sections, 1):
        for kind, relation, content in (
            ("headerReference", RT.HEADER, CONTENT_TYPE.WML_HEADER),
            ("footerReference", RT.FOOTER, CONTENT_TYPE.WML_FOOTER),
        ):
            for node in section._sectPr.findall(qn(f"w:{kind}")):
                rid = node.get(qn("r:id"))
                rel = document.part.rels.get(rid)
                variant = node.get(qn("w:type"))
                valid = (
                    variant in {"default", "first", "even"}
                    and rel is not None
                    and not rel.is_external
                    and rel.reltype == relation
                    and rel.target_part.content_type == content
                )
                if not valid:
                    issues.append(
                        Diagnostic(
                            location,
                            f"第 {index} 节 {kind} 关系无效，r:id={rid or '缺失'}",
                            "DOCX_RELATIONSHIP_INVALID",
                        )
                    )
                if relation == RT.FOOTER:
                    linked[variant] = valid and str(rel.target_part.partname) in page_parts
        first = section.different_first_page_header_footer
        even = document.settings.odd_and_even_pages_header_footer
        normal = linked.get("default", False)
        possible = normal or (even and linked.get("even", False))
        # Pagination decides which additional page types actually occur.
        if index <= front_count:
            sections.append(possible or (first and linked.get("first", False)))
        elif first:
            sections.append(linked.get("first", False))
        elif even and (start := section._sectPr.find(qn("w:pgNumType"))) is not None and start.get(qn("w:start")):
            sections.append(normal if int(start.get(qn("w:start"))) % 2 else linked.get("even", False))
        else:
            sections.append(possible)
    return sections, issues


def _compare_body_fields_and_links(ready, document, fields, positions, toc, location, bookmarks):
    # Word may serialize a native anchor as a complex HYPERLINK field on save.
    links = []

    def in_toc(pos):
        return any(field.start < pos < field.end for field in toc)

    def source_at(pos):
        for mark in bookmarks.values():
            if mark.start < pos < mark.end and (match := re.fullmatch(SOURCE_PATTERN, mark.name, re.I)):
                index = int(match[1])
                if index < len(ready.manuscript.sources):
                    return Location(ready.manuscript.sources[index], int(match[2]))
        return location

    for field in fields:
        if field.kind in {"REF", "SEQ", "TOC"}:
            continue
        if field.kind in {"PAGEREF", "HYPERLINK"} and in_toc(field.start):
            if field.kind == "PAGEREF" or (field.target or "").startswith("#"):
                continue
        elif field.kind == "HYPERLINK":
            links.append((field.start, field.target or "", "HYPERLINK"))
            continue
        yield Diagnostic(
            source_at(field.start),
            f"{document.part.partname} 正文含非预期域 {field.kind}（节点 {field.start}）",
            "DOCX_FIELD_UNEXPECTED",
        )
    for link in document.element.iter(qn("w:hyperlink")):
        pos = positions[link]
        if in_toc(pos):
            continue
        rid = link.get(qn("r:id"))
        rel = document.part.rels.get(rid)
        anchor = link.get(qn("w:anchor"))
        value = rel.target_ref if rel is not None and rel.is_external else ""
        if anchor:
            value += "#" + anchor
        links.append((pos, value, "w:hyperlink"))
    for span, actual in zip_longest(ready.links, sorted(links)):
        if span:
            target = ready.link_targets[span]
            expected = "#" + bookmark_name(target.value) if target.internal else target.value
        else:
            expected = None
        if not actual or actual[1] != expected:
            detail = f"{actual[2]}（节点 {actual[0]}）目标或顺序与源稿不符" if actual else "正文缺少源稿链接"
            yield Diagnostic(
                span.location if span else source_at(actual[0]),
                f"{document.part.partname} {detail}",
                "DOCX_SOURCE_LINK_TARGET",
            )


def _compare_source(ready: ReadyDocument, output: Location, actual_refs: list[str], bookmarks: set[str]):
    expected = defaultdict(list)
    targets = {bookmark_name(key).casefold(): key for key in ready.targets}
    expected_refs = [bookmark_name(ref.text).casefold() for ref in ready.references]
    for name, reference in zip(expected_refs, ready.references, strict=True):
        expected[name].append(reference.location)
    actual = Counter(actual_refs)

    issues = []
    for location, target in ready.numbers.items():
        if target.key and bookmark_name(target.key).casefold() not in bookmarks:
            issues.append(Diagnostic(location, f"成品缺少目标书签 {target.key}", "DOCX_SOURCE_BOOKMARK_MISSING"))

    for name, locations in expected.items():
        if actual[name] < len(locations):
            source_locations = tuple(dict.fromkeys(locations))
            hint = None
            if len(source_locations) > 1:
                hint = "该目标在源稿中的引用位置 " + "、".join(map(str, source_locations))
            issues.append(
                Diagnostic(
                    source_locations[0],
                    f"目标 {targets[name]} 的引用域不足，源稿 {len(locations)} 处，成品 {actual[name]} 处",
                    "DOCX_SOURCE_REF_MISSING",
                    hint,
                )
            )
    for name, count in actual.items():
        wanted_count = len(expected.get(name, ()))
        if count > wanted_count:
            issues.append(
                Diagnostic(
                    output,
                    f"目标 {targets.get(name, name)} 的引用域多出 {count - wanted_count} 处",
                    "DOCX_SOURCE_REF_EXTRA",
                )
            )
    if actual == Counter(expected_refs) and actual_refs != expected_refs:
        for index, (wanted, found) in enumerate(zip(expected_refs, actual_refs, strict=True)):
            if wanted != found:
                issues.append(
                    Diagnostic(
                        ready.references[index].location,
                        f"第 {index + 1} 个正文引用应指向 {targets[wanted]}，成品指向 {targets[found]}",
                        "DOCX_SOURCE_REF_ORDER",
                    )
                )
                break
    return {
        "input": str(ready.manuscript.path),
        "expected_refs": len(ready.references),
        "actual_refs": actual.total(),
        "expected_bookmarks": len(targets),
        "matched_bookmarks": len(targets.keys() & bookmarks),
    }, issues


def _compare_sequences(ready, output, bookmarks, fields):
    expected = Counter(target.kind.sequence.casefold() for target in ready.numbers.values())
    sequences = [field for field in fields if field.kind == "SEQ" and field.end is not None]
    actual = Counter((field.target or "").casefold() for field in sequences)
    issues = []
    for sequence in sorted(expected.keys() | actual.keys()):
        if expected[sequence] != actual[sequence]:
            issues.append(
                Diagnostic(
                    output,
                    f"序列 {sequence or '未指定名称'} 的域数量不符，源稿 {expected[sequence]} 处，成品 {actual[sequence]} 处",
                    "DOCX_SOURCE_SEQUENCE_COUNT",
                )
            )
    ordinals = {}
    seen: Counter[str] = Counter()
    for field in sequences:
        key = (field.target or "").casefold()
        seen[key] += 1
        ordinals[field.start] = seen[key]
    starts = [field.start for field in sequences]
    for location, target in ready.numbers.items():
        if not target.key:
            continue
        match = bookmarks.get(bookmark_name(target.key).casefold())
        if match is None:
            continue  # The missing target bookmark is reported by _compare_source.
        inside = sequences[bisect_right(starts, match.start) : bisect_right(starts, match.end)]
        if (
            len(inside) != 1
            or inside[0].end >= match.end
            or ordinals[inside[0].start] != target.number
            or ((inside[0].target or "").casefold() != target.kind.sequence.casefold())
        ):
            issues.append(
                Diagnostic(
                    location,
                    f"目标 {target.key} 的书签应包围第 {target.number} 个完整的 {target.kind.sequence} 序列域",
                    "DOCX_SOURCE_SEQUENCE_TARGET",
                )
            )
    return {"expected_sequences": expected.total(), "actual_sequences": actual.total()}, issues


def _bookmarks(root, positions):
    start, end = qn("w:bookmarkStart"), qn("w:bookmarkEnd")
    pending = {}
    completed = []
    errors = 0
    for element in root.iter(start, end):
        identifier = element.get(qn("w:id"))
        if element.tag == start:
            name = element.get(qn("w:name"))
            if not identifier or not name or identifier in pending:
                errors += 1
            else:
                pending[identifier] = (name.casefold(), positions[element])
        elif identifier in pending:
            name, begin = pending.pop(identifier)
            completed.append(Bookmark(name, begin, positions[element]))
        else:
            errors += 1
    return completed, errors + len(pending)


def _instruction(text: str) -> tuple[str, str | None] | None:
    tokens = [quoted or plain for quoted, plain in _FIELD_TOKENS.findall(text)]
    if not tokens:
        return None
    kind = tokens[0].upper()
    target = tokens[1] if len(tokens) > 1 and not tokens[1].startswith("\\") else None
    if kind == "HYPERLINK" and len(tokens) >= 3 and tokens[1].lower() == r"\l":
        target = "#" + tokens[2]
    return kind, target


def _fields(root, positions):
    marker, code, simple = qn("w:fldChar"), qn("w:instrText"), qn("w:fldSimple")
    instructions = []
    pending: list[tuple[int, list[str] | None, int | None]] = []
    errors = 0
    for element in root.iter(marker, code, simple):
        if element.tag == simple:
            instruction = _instruction(element.get(qn("w:instr"), ""))
            if instruction:
                instructions.append(
                    Field(*instruction, positions[element], max(positions[node] for node in element.iter()))
                )
            else:
                errors += 1
        elif element.tag == code:
            if pending and pending[-1][1] is not None:
                pending[-1][1].append(element.text or "")
            else:
                errors += 1
        else:
            kind = element.get(qn("w:fldCharType"))
            if kind == "begin":
                pending.append((positions[element], [], None))
            elif not pending:
                errors += 1
            elif kind == "separate" and (parts := pending[-1][1]) is not None:
                start = pending[-1][0]
                instruction = _instruction("".join(parts))
                index = None
                if instruction:
                    index = len(instructions)
                    instructions.append(Field(*instruction, start, None))
                pending[-1] = (start, None, index)
            elif kind == "end":
                _, _, index = pending.pop()
                if index is not None:
                    instructions[index] = replace(instructions[index], end=positions[element])
                else:
                    errors += 1
            else:
                errors += 1
    return sorted(instructions, key=lambda instruction: instruction.start), errors + len(pending)


def _section(section):
    result = {}
    for key, property_name in (
        ("width", "page_width"),
        ("height", "page_height"),
        ("top", "top_margin"),
        ("bottom", "bottom_margin"),
        ("left", "left_margin"),
        ("right", "right_margin"),
    ):
        value = getattr(section, property_name)
        if value is not None:
            result[f"{key}_cm"] = round(value.cm, 3)
    start = section._sectPr.find(qn("w:pgNumType"))
    if start is not None and (number := start.get(qn("w:start"))) is not None:
        result["start_page"] = int(number)
    return result


def _style(style):
    result: dict[str, str | float | bool | None] = {}
    font = style.font
    rpr = style.element.rPr
    pf = style.paragraph_format
    fonts = rpr.find(qn("w:rFonts")) if rpr is not None else None
    spacing = style.element.xpath("./w:pPr/w:spacing")
    indent = style.element.xpath("./w:pPr/w:ind")
    if fonts is not None:
        result.update(font=fonts.get(qn("w:ascii")), east_asia_font=fonts.get(qn("w:eastAsia")))
    if font.size is not None:
        result["size_pt"] = font.size.pt
    if font.bold is not None:
        result["bold"] = font.bold
    if pf.alignment is not None:
        result["alignment"] = pf.alignment.name.lower()
    for name in ("page_break_before", "keep_together", "keep_with_next"):
        if (value := getattr(pf, name)) is not None:
            result[name] = value
    if indent and (chars := indent[0].get(qn("w:firstLineChars"))) is not None:
        result["first_line_chars"] = int(chars) / 100
    if spacing:
        properties = {key.rsplit("}", 1)[-1]: value for key, value in spacing[0].attrib.items()}
        if "line" in properties:
            rule = properties.get("lineRule", "auto")
            result["line_spacing_rule"] = {"auto": "multiple", "exact": "exact", "atLeast": "at_least"}[rule]
            result["line_spacing"] = int(properties["line"]) / (240 if rule == "auto" else 20)
        for key in ("before", "after"):
            if key in properties:
                result[f"{key}_pt"] = int(properties[key]) / 20
            if key + "Lines" in properties:
                result[f"{key}_lines"] = int(properties[key + "Lines"]) / 100
    return result
