"""Index fields, bookmarks and links across Word stories and compare them with source targets."""

import re
from bisect import bisect_right
from collections import Counter, defaultdict
from dataclasses import dataclass, replace
from itertools import zip_longest

from docx.opc.part import Part
from docx.oxml.ns import qn

from agentdocxkit.diagnostics import Diagnostic, Location
from agentdocxkit.domain.conventions import BODY_BOOKMARK, bookmark_name, source_location
from agentdocxkit.ooxml.package import inspect_relationships
from agentdocxkit.ooxml.style_names import REFERENCES
from agentdocxkit.ooxml.xml import toc_instruction
from agentdocxkit.preparation import ReadyDocument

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
    switches: tuple[str, ...]
    start: int
    result_start: int
    end: int | None
    locked: bool

    @property
    def paragraph_number(self):
        return any(s in {r"\r", r"\n", r"\w"} for s in self.switches)

    def contains_result(self, pos):
        return self.end is not None and self.result_start <= pos <= self.end


@dataclass(frozen=True)
class StoryIndex:
    """Body coordinates and cross-story counts from a single scan of Word parts."""

    positions: dict
    nodes: tuple
    bookmarks: dict[str, Bookmark]
    instructions: list[Field]
    tocs: tuple[Field, ...]
    images: dict
    page_parts: set[str]
    fields: dict[str, int]
    sequences: dict[str, int]
    bookmark_count: int

    def in_toc(self, pos):
        return any(toc.contains_result(pos) for toc in self.tocs)

    @property
    def body_start(self) -> Bookmark | None:
        return self.bookmarks.get(BODY_BOOKMARK.casefold())


def _inspect_story(part, location, decoded, diagnostics):
    name, root = str(part.partname), part.element
    linked, issues = inspect_relationships(part, location, decoded)
    diagnostics.extend(issues)
    positions = {element: index for index, element in enumerate(root.iter())}
    bookmarks, bookmark_errors = _bookmarks(root, positions)
    if bookmark_errors:
        diagnostics.append(
            Diagnostic(location, f"{name} has {bookmark_errors} invalid bookmark boundaries", "DOCX_BOOKMARK_INVALID")
        )
    instructions, field_errors = _fields(root, positions)
    if field_errors:
        diagnostics.append(
            Diagnostic(location, f"{name} has {field_errors} incomplete Word fields", "DOCX_FIELD_INVALID")
        )
    return positions, bookmarks, instructions, linked


def inspect_stories(document, stories, location):
    body = document.element
    diagnostics: list[Diagnostic] = []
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
        positions, bookmarks, instructions, linked = _inspect_story(part, location, decoded, diagnostics)
        names.update(bookmark.name for bookmark in bookmarks)
        if root is body:
            images = linked
            body_positions = positions
            body_bookmarks = {bookmark.name: bookmark for bookmark in bookmarks}
            body_fields = instructions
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
            diagnostics.append(Diagnostic(location, f"Duplicate Word bookmark: {target}", "DOCX_BOOKMARK_DUPLICATE"))
    for code, links in (("DOCX_REF_UNRESOLVED", references), ("DOCX_LINK_UNRESOLVED", anchors)):
        for name, target in dict.fromkeys(links):
            if not target or names[target.casefold()] != 1:
                diagnostics.append(
                    Diagnostic(
                        location, f"{name} cannot resolve a unique bookmark: {target or 'unspecified target'}", code
                    )
                )

    return StoryIndex(
        body_positions,
        tuple(body_positions),
        body_bookmarks,
        body_fields,
        tuple(f for f in body_fields if f.kind == "TOC" and f.end is not None),
        images,
        page_parts,
        dict(sorted(fields.items())),
        dict(sorted(sequences.items())),
        names.total(),
    ), diagnostics


def compare_fields(ready, document, index: StoryIndex, location):
    diagnostics = []
    body_fields = index.instructions
    toc = index.tocs
    expected_toc = int(ready.profile.contents.enabled)
    if len(toc) != expected_toc or index.fields.get("TOC", 0) != expected_toc:
        diagnostics.append(Diagnostic(location, "Native TOC field count differs from the layout", "DOCX_TOC_MISSING"))
    diagnostics.extend(_compare_body_fields_and_links(ready, document, index, location))
    actual_refs = [field.target.casefold() for field in body_fields if field.kind == "REF" and field.target]
    refs, ref_issues = _compare_source(ready, location, actual_refs, set(index.bookmarks))
    sequences, seq_issues = _compare_sequences(ready, location, index)
    diagnostics.extend(_compare_bibliography(ready, document, index))
    return {**refs, **sequences}, diagnostics + ref_issues + seq_issues


def _compare_body_fields_and_links(ready, document, index, location):
    # Word may serialize a native anchor as a complex HYPERLINK field on save.
    links: list[tuple[int, str, str]] = []

    positions, bookmarks = index.positions, index.bookmarks

    sources = ready.manuscript.sources

    def source_at(pos):
        for mark in bookmarks.values():
            if mark.start < pos < mark.end and (origin := source_location(mark.name, sources)):
                return origin
        return location

    yield from _classify_fields(ready, document, index, source_at, links)
    for link in document.element.iter(qn("w:hyperlink")):
        pos = positions[link]
        if index.in_toc(pos):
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
            detail = (
                f"{actual[2]} at node {actual[0]} differs in target or order"
                if actual
                else "Missing source link in body"
            )
            yield Diagnostic(
                span.location if span else source_at(actual[0]),
                f"{document.part.partname} {detail}",
                "DOCX_SOURCE_LINK_TARGET",
            )


def _classify_fields(ready, document, index, source_at, links):
    references = {t.bookmark.casefold() for t in ready.semantics.targets.values() if t.kind.sequence is None}
    for field in index.instructions:
        if field.kind in {"REF", "SEQ", "TOC", "PAGEREF"}:
            if problem := _field_problem(field, references, ready, document):
                yield Diagnostic(
                    source_at(field.start), f"{field.kind} {field.target or ''} {problem}", "DOCX_FIELD_SEMANTICS"
                )
            if field.kind != "PAGEREF":
                continue
        if field.kind in {"PAGEREF", "HYPERLINK"} and index.in_toc(field.start):
            if field.kind == "PAGEREF" or (field.target or "").startswith("#"):
                continue
        elif field.kind == "HYPERLINK":
            links.append((field.start, field.target or "", "HYPERLINK"))
            continue
        yield Diagnostic(
            source_at(field.start),
            f"{document.part.partname} unexpected body field {field.kind} at node {field.start}",
            "DOCX_FIELD_UNEXPECTED",
        )


def _field_problem(field, references, ready, document):
    if field.locked:
        return "Locked field cannot update automatically"
    switches = field.switches
    if field.kind == "SEQ" and switches not in ((), (r"\n",)):
        return "Sequence fields must increment consecutively in decimal"
    if field.kind == "REF":
        numbered = (field.target or "").casefold() in references
        if r"\h" not in switches or field.paragraph_number != numbered or len(switches) != 1 + int(numbered):
            return "References must retain hyperlinks and use the target's numbering format"
    if field.kind == "TOC":
        expected = _instruction(toc_instruction(ready.profile, document.styles))
        if field.target or not expected or switches != expected[2]:
            return "TOC range or switches differ from the layout"
    if field.kind == "PAGEREF" and switches not in ((), (r"\h",)):
        return "Unexpected TOC page reference switches"
    return None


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
                    location, f"Missing target bookmark {target.key or target.bookmark}", "DOCX_SOURCE_BOOKMARK_MISSING"
                )
            )

    for name, locations in expected.items():
        if actual[name] < len(locations):
            source_locations = tuple(dict.fromkeys(locations))
            hint = None
            if len(source_locations) > 1:
                hint = "Source references at " + ", ".join(map(str, source_locations))
            issues.append(
                Diagnostic(
                    source_locations[0],
                    f"Too few references to {targets[name]} (source {len(locations)}, DOCX {actual[name]})",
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
                    f"Found {count - wanted_count} extra references to {targets.get(name, name)}",
                    "DOCX_SOURCE_REF_EXTRA",
                )
            )
    if actual == Counter(expected_refs) and actual_refs != expected_refs:
        for index, (wanted, found) in enumerate(zip(expected_refs, actual_refs, strict=True)):
            if wanted != found:
                issues.append(
                    Diagnostic(
                        ready.semantics.references[index].location,
                        f"Body reference {index + 1} should target {targets[wanted]}, found {targets[found]}",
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


def _compare_bibliography(ready, document, index):
    entries = [(loc, t) for loc, t in ready.semantics.numbers.items() if t.kind.sequence is None]
    if not entries:
        return
    names = {target.bookmark.casefold(): loc for loc, target in entries}
    for field in index.instructions:
        if field.kind == "REF" and (field.target or "").casefold() in names and not field.paragraph_number:
            yield Diagnostic(
                names[field.target.casefold()],
                "Citations must reference the paragraph number rather than the full entry",
                "DOCX_REFERENCE_NUMBERING",
            )
            break
    style = document.styles[REFERENCES].style_id if REFERENCES in document.styles else None
    paragraphs = [p for p in document.element.body.p_lst if style and p.style == style]
    for i, (location, target) in enumerate(entries):
        if i >= len(paragraphs):
            yield Diagnostic(location, "Missing numbered bibliography paragraph", "DOCX_REFERENCE_NUMBERING")
            break
        para = paragraphs[i]
        mark = index.bookmarks.get(target.bookmark.casefold())
        if not mark or not index.positions[para] < mark.start < mark.end <= max(
            index.positions[n] for n in para.iter()
        ):
            yield Diagnostic(
                location,
                f"Entry {target.key} needs a matching bookmark and the shared numbered list",
                "DOCX_REFERENCE_NUMBERING",
            )


def _label_matches(nodes, mark, field, target):
    """The REF bookmark must contain just the configured prefix, live number and suffix."""
    first, last = nodes[mark.start], nodes[mark.end]
    if next(first.iterancestors(qn("w:p")), None) is not next(last.iterancestors(qn("w:p")), None):
        return False
    parts = ["", "", ""]
    for pos in range(mark.start + 1, mark.end):
        el = nodes[pos]
        if el.tag == qn("w:t"):
            if field.start <= pos < field.result_start:
                return False
            part = 0 if pos < field.start else 1 if field.contains_result(pos) else 2
            parts[part] += el.text or ""
        elif el.tag in _NON_LABEL:
            return False
        elif el.tag in {qn("w:fldSimple"), qn("w:fldChar")} and not field.start <= pos <= field.end:
            return False
    before, _, after = target.pattern.partition("{n}")
    return parts == [before, str(target.number), after]


_NON_LABEL = {
    qn(tag)
    for tag in (
        "m:oMath",
        "w:tab",
        "w:br",
        "w:cr",
        "w:drawing",
        "w:pict",
        "w:object",
        "w:sym",
        "w:p",
        "w:noBreakHyphen",
    )
}


def _compare_sequences(ready, output, index):
    bookmarks, fields = index.bookmarks, index.instructions
    expected = Counter(
        target.kind.sequence.casefold() for target in ready.semantics.numbers.values() if target.kind.sequence
    )
    sequences = [field for field in fields if field.kind == "SEQ" and field.end is not None]
    actual: Counter[str] = Counter()
    ordinals = {}
    for field in sequences:
        key = (field.target or "").casefold()
        actual[key] += 1
        ordinals[field.start] = actual[key]
    issues = []
    for sequence in sorted(expected.keys() | actual.keys()):
        if expected[sequence] != actual[sequence]:
            issues.append(
                Diagnostic(
                    output,
                    f"Field count mismatch for {sequence or 'unnamed sequence'} (source {expected[sequence]}, DOCX {actual[sequence]})",
                    "DOCX_SOURCE_SEQUENCE_COUNT",
                )
            )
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
            or not _label_matches(index.nodes, match, inside[0], target)
            or ((inside[0].target or "").casefold() != target.kind.sequence.casefold())
        ):
            issues.append(
                Diagnostic(
                    location,
                    f"Bookmark {target.key or target.bookmark} must enclose only the complete {target.kind.sequence} field number {target.number} and its prefix and suffix",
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


def _switches(kind, args):
    """Keep switch arguments attached while ignoring Word's presentation-only options."""
    options = []
    tokens = iter(args)
    for token in tokens:
        key = token.casefold()
        if key in {r"\*", r"\o", r"\t"}:
            value = next(tokens, "").casefold()
            if key == r"\*" and (value in {"mergeformat", "charformat"} or (kind == "SEQ" and value == "arabic")):
                continue
            key += " " + value
        options.append(key)
    return tuple(sorted(options))


def _instruction(text: str) -> tuple[str, str | None, tuple[str, ...]] | None:
    tokens = [quoted or plain for quoted, plain in _FIELD_TOKENS.findall(text)]
    if not tokens:
        return None
    kind = tokens[0].upper()
    target = tokens[1] if len(tokens) > 1 and not tokens[1].startswith("\\") else None
    if kind == "HYPERLINK" and len(tokens) >= 3 and tokens[1].lower() == r"\l":
        target = "#" + tokens[2]
    return kind, target, _switches(kind, tokens[2 if target else 1 :])


def _fields(root, positions):
    marker, code, simple = qn("w:fldChar"), qn("w:instrText"), qn("w:fldSimple")
    instructions = []
    pending: list[tuple[int, list[str] | None, int | None, bool]] = []
    errors = 0
    for element in root.iter(marker, code, simple):
        locked = element.get(qn("w:fldLock"), "0") not in ("0", "false", "off")
        if element.tag == simple:
            instruction = _instruction(element.get(qn("w:instr"), ""))
            if instruction:
                instructions.append(
                    Field(
                        *instruction,
                        positions[element],
                        positions[element] + 1,
                        max(positions[node] for node in element.iter()),
                        locked,
                    )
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
                pending.append((positions[element], [], None, locked))
            elif not pending:
                errors += 1
            elif kind == "separate" and (parts := pending[-1][1]) is not None:
                start, _, _, locked = pending[-1]
                instruction = _instruction("".join(parts))
                index = None
                if instruction:
                    index = len(instructions)
                    instructions.append(Field(*instruction, start, positions[element] + 1, None, locked))
                pending[-1] = (start, None, index, locked)
            elif kind == "end":
                _, _, index, _ = pending.pop()
                if index is not None:
                    instructions[index] = replace(instructions[index], end=positions[element])
                else:
                    errors += 1
            else:
                errors += 1
    return sorted(instructions, key=lambda instruction: instruction.start), errors + len(pending)
