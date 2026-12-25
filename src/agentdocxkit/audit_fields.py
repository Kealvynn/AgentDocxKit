"""Index fields, bookmarks and links across Word stories and compare them with source targets."""

import re
from bisect import bisect_right
from collections import Counter, defaultdict
from dataclasses import dataclass, replace
from itertools import zip_longest

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from docx.oxml.ns import nsmap, qn

from .audit_package import inspect_relationships
from .diagnostics import Diagnostic, Location
from .style_names import REFERENCES
from .validate import ReadyDocument
from .word_xml import BODY_BOOKMARK, SOURCE_PATTERN, bookmark_name

_FIELD_TOKENS = re.compile(r'"([^"]+)"|(\S+)')


@dataclass(frozen=True)
class Bookmark:
    name: str
    start: int
    end: int


@dataclass(frozen=True)
class Field:
    kind: str
    target: str | None
    paragraph_number: bool
    start: int
    end: int | None


@dataclass(frozen=True)
class StoryIndex:
    """Body coordinates and cross-story counts from a single scan of Word parts."""

    positions: dict
    bookmarks: dict[str, Bookmark]
    instructions: list[Field]
    images: dict
    page_parts: set[str]
    fields: dict[str, int]
    sequences: dict[str, int]
    bookmark_count: int

    @property
    def body_start(self) -> Bookmark | None:
        return self.bookmarks.get(BODY_BOOKMARK.casefold())


def inspect_stories(document, stories, location):
    body = document.element
    diagnostics = []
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

    return StoryIndex(
        body_positions,
        body_bookmarks,
        body_fields,
        images,
        page_parts,
        dict(sorted(fields.items())),
        dict(sorted(sequences.items())),
        names.total(),
    ), diagnostics


def compare_fields(ready, document, index: StoryIndex, location):
    diagnostics = []
    body_fields = index.instructions
    toc = [f for f in body_fields if f.kind == "TOC" and f.end is not None]
    expected_toc = int(ready.profile.contents.enabled)
    if len(toc) != expected_toc or index.fields.get("TOC", 0) != expected_toc:
        diagnostics.append(Diagnostic(location, "正文中的原生目录域数量与版式不符", "DOCX_TOC_MISSING"))
    diagnostics.extend(
        _compare_body_fields_and_links(ready, document, body_fields, index.positions, toc, location, index.bookmarks)
    )
    actual_refs = [field.target.casefold() for field in body_fields if field.kind == "REF" and field.target]
    refs, ref_issues = _compare_source(ready, location, actual_refs, set(index.bookmarks))
    sequences, seq_issues = _compare_sequences(ready, location, index.bookmarks, body_fields)
    diagnostics.extend(_compare_bibliography(ready, document, index))
    return {**refs, **sequences}, diagnostics + ref_issues + seq_issues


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
    for span, actual in zip_longest(ready.semantics.links, sorted(links)):
        if span:
            target = ready.semantics.link_targets[span]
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
    names = {key: name.casefold() for key, target in ready.semantics.targets.items() if (name := target.bookmark)}
    targets = {name: key for key, name in names.items()}
    expected_refs = [names[ref.text] for ref in ready.semantics.references]
    for name, reference in zip(expected_refs, ready.semantics.references, strict=True):
        expected[name].append(reference.location)
    actual = Counter(actual_refs)

    issues = []
    for location, target in ready.semantics.numbers.items():
        if target.bookmark and target.bookmark.casefold() not in bookmarks:
            issues.append(
                Diagnostic(
                    location, f"成品缺少目标书签 {target.key or target.bookmark}", "DOCX_SOURCE_BOOKMARK_MISSING"
                )
            )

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
                        ready.semantics.references[index].location,
                        f"第 {index + 1} 个正文引用应指向 {targets[wanted]}，成品指向 {targets[found]}",
                        "DOCX_SOURCE_REF_ORDER",
                    )
                )
                break
    return {
        "input": str(ready.manuscript.path),
        "expected_refs": len(ready.semantics.references),
        "actual_refs": actual.total(),
        "expected_bookmarks": len(targets),
        "matched_bookmarks": len(targets.keys() & bookmarks),
    }, issues


def _reference_list_valid(document, num_id, pattern):
    """Follow the actual paragraph → list instance → level, including Word's restart override."""
    try:
        root = document.part.part_related_by(RT.NUMBERING).element
    except (KeyError, ValueError, AttributeError):
        return False
    if not num_id.isdecimal() or not num_id.strip("0"):
        return False
    num = root.find(f"w:num[@w:numId='{num_id}']", nsmap)
    if num is None:
        return False
    abstract = num.xpath("./w:abstractNumId/@w:val")
    if len(abstract) != 1 or not abstract[0].isdecimal():
        return False
    path = f"./w:abstractNum[@w:abstractNumId='{abstract[0]}']/w:lvl[@w:ilvl='0']"
    override = "./w:lvlOverride[@w:ilvl='0']"
    levels = num.xpath(override + "/w:lvl") or root.xpath(path)
    if len(levels) != 1:
        return False
    level = levels[0]
    start = num.xpath(override + "/w:startOverride/@w:val") or level.xpath("./w:start/@w:val", namespaces=nsmap)
    return (
        start == ["1"]
        and level.xpath("./w:numFmt/@w:val", namespaces=nsmap) == ["decimal"]
        and level.xpath("./w:lvlText/@w:val", namespaces=nsmap) == [pattern.replace("{n}", "%1")]
    )


def _compare_bibliography(ready, document, index):
    entries = [(loc, t) for loc, t in ready.semantics.numbers.items() if t.kind.sequence is None]
    if not entries:
        return
    names = {target.bookmark.casefold(): loc for loc, target in entries}
    for field in index.instructions:
        if field.kind == "REF" and (field.target or "").casefold() in names and not field.paragraph_number:
            yield Diagnostic(
                names[field.target.casefold()], "文献引用须引用段落编号，不能引用文献全文", "DOCX_REFERENCE_NUMBERING"
            )
            break
    style = document.styles[REFERENCES].style_id if REFERENCES in document.styles else None
    paragraphs = [p for p in document.element.body.p_lst if style and p.style == style]
    num_id = None
    for i, (location, target) in enumerate(entries):
        if i >= len(paragraphs):
            yield Diagnostic(location, "缺少文献编号段落", "DOCX_REFERENCE_NUMBERING")
            break
        para = paragraphs[i]
        ids = para.xpath("./w:pPr/w:numPr/w:numId/@w:val")
        if num_id is None and len(ids) == 1:
            num_id = ids[0]
            if not _reference_list_valid(document, num_id, target.pattern):
                yield Diagnostic(location, "文献列表的编号格式或起始值与版式不符", "DOCX_REFERENCE_NUMBERING")
        mark = index.bookmarks.get(target.bookmark.casefold())
        if (
            ids != [num_id]
            or para.xpath("./w:pPr/w:numPr/w:ilvl/@w:val") not in ([], ["0"])
            or not mark
            or not index.positions[para] < mark.start < mark.end <= max(index.positions[n] for n in para.iter())
        ):
            yield Diagnostic(
                location, f"文献 {target.key} 须具有对应书签并使用同一个自动编号列表", "DOCX_REFERENCE_NUMBERING"
            )


def _compare_sequences(ready, output, bookmarks, fields):
    expected = Counter(
        target.kind.sequence.casefold() for target in ready.semantics.numbers.values() if target.kind.sequence
    )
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
    for location, target in ready.semantics.numbers.items():
        if not target.bookmark or not target.kind.sequence:
            continue
        match = bookmarks.get(target.bookmark.casefold())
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
                    f"目标 {target.key or target.bookmark} 的书签应包围第 {target.number} 个完整的 {target.kind.sequence} 序列域",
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


def _instruction(text: str) -> tuple[str, str | None, bool] | None:
    tokens = [quoted or plain for quoted, plain in _FIELD_TOKENS.findall(text)]
    if not tokens:
        return None
    kind = tokens[0].upper()
    target = tokens[1] if len(tokens) > 1 and not tokens[1].startswith("\\") else None
    if kind == "HYPERLINK" and len(tokens) >= 3 and tokens[1].lower() == r"\l":
        target = "#" + tokens[2]
    return kind, target, kind == "REF" and any(t.lower() in {r"\r", r"\n", r"\w"} for t in tokens[2:])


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
