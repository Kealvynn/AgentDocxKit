"""Compare ordered source content with the actual paragraphs and tables in each chapter."""

from bisect import bisect_right
from dataclasses import dataclass
from hashlib import sha256
from itertools import zip_longest

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph as WordParagraph

from agentdocxkit.diagnostics import Diagnostic, Location
from agentdocxkit.domain.conventions import TOC_PLACEHOLDER, bookmark_name, chapter_bookmark
from agentdocxkit.domain.model import (
    Bibliography,
    CaptionedBlock,
    CodeBlock,
    Equation,
    Figure,
    Heading,
    Paragraph,
    Table,
    walk_blocks,
)
from agentdocxkit.domain.numbered import caption_settings
from agentdocxkit.inspection.cover import compare_minimal_logo
from agentdocxkit.inspection.fields import StoryIndex
from agentdocxkit.inspection.numbering import NumberingAudit
from agentdocxkit.ooxml import style_names
from agentdocxkit.ooxml.package import is_code_table, physical_rows, picture_blips
from agentdocxkit.ooxml.style_names import REFERENCES_HEADING, heading_style


def _compact(text):
    return "".join(text.split())


# Word removes explicit defaults and may split or merge math runs.
_MATH_DEFAULTS = {
    ("d", "begChr"): "(",
    ("d", "endChr"): ")",
    ("d", "sepChr"): "|",
    ("nary", "chr"): "∫",
    ("acc", "chr"): "̂",
    ("f", "type"): "bar",
    ("bar", "pos"): "bot",
}


def _math(element):
    def tokens(node):
        tag = node.tag.rsplit("}", 1)[-1]
        if node.tag == qn("w:lastRenderedPageBreak"):
            return
        if tag == "t":
            yield from _compact(node.text or "").replace("ℓ", "l").replace("−", "-")
            return
        if tag in {"ctrlPr", "rPr", "argPr", "proofErr", "bookmarkStart", "bookmarkEnd"}:
            return
        if tag.endswith("Pr"):
            props = []
            for prop in node:
                key = prop.tag.rsplit("}", 1)[-1]
                value = prop.get(qn("m:val"), "1")
                if key == "ctrlPr" or value == _MATH_DEFAULTS.get((tag[:-2], key)):
                    continue
                if key in {"degHide", "subHide", "supHide", "grow", "hideTop", "hideBot", "hideLeft", "hideRight"}:
                    if value in {"false", "off", "0"}:
                        continue
                    value = "1"
                props.append((key, value))
            if props:
                yield (tag, tuple(sorted(props)))
            return
        if tag != "r":
            yield ("open", tag)
        for child in node:
            yield from tokens(child)
        if tag != "r":
            yield ("close", tag)

    return tuple(tokens(element))


def _tokens(parts):
    """Join split runs, preserving whitespace and positions of math and live references."""
    result = []
    pending = []
    for part in parts:
        if isinstance(part, str):
            if part:
                pending.append(part)
            continue
        if pending:
            result.append("".join(pending))
            pending.clear()
        result.append(part)
    if pending:
        result.append("".join(pending))
    return tuple(result)


def _spans(ready, spans):
    for span in spans:
        if span.children:
            yield from _spans(ready, span.children)
        elif span.kind == "math":
            yield _math(ready.resources.math[span.text])
        elif span.kind == "ref":
            target = ready.semantics.targets[span.text]
            yield ("REF",)
            yield target.display
        elif span.kind == "break":
            yield "\n"
        elif span.kind in {"text", "code"}:
            yield span.text


def _source_text(ready, spans, prefix=""):
    return _tokens((prefix, *_spans(ready, spans)))


def _word_parts(element, references):
    for node in element.iter(
        qn("w:t"), qn("w:tab"), qn("w:br"), qn("w:cr"), qn("m:oMath"), qn("w:fldChar"), qn("w:fldSimple")
    ):
        if node in references:
            yield ("REF",)
        elif node.tag == qn("m:oMath"):
            yield _math(node)
        elif node.tag == qn("w:t"):
            yield node.text or ""
        elif node.tag == qn("w:tab") and node.getparent().tag == qn("w:r"):
            yield "\t"
        elif node.tag == qn("w:cr") or (
            node.tag == qn("w:br") and node.get(qn("w:type"), "textWrapping") == "textWrapping"
        ):
            yield "\n"


def _equation_parts(ready, block, label):
    config = ready.profile.equations
    math = _math(ready.resources.math[block.latex])
    if not label:
        return (math,)
    left = label if config.number_side == "left" else ""
    right = "\t" + label if config.number_side == "right" else ""
    return _tokens((left, "" if config.alignment == "left" else "\t", math, right))


def _source_rows(ready, block):
    merge = block.merge_first_column
    if merge is None:
        merge = ready.profile.tables.merge_first_column
    group = False
    for i, row in enumerate(block.rows):
        state = None
        if merge and i:
            group = group or bool(row[0])
            if not row[0] and group:
                state = "continue"
            elif row[0] and i + 1 < len(block.rows) and not block.rows[i + 1][0]:
                state = "restart"
        cells = tuple(((1, state if j == 0 else None, None), _source_text(ready, spans)) for j, spans in enumerate(row))
        yield 0, 0, cells


@dataclass(frozen=True, slots=True)
class Item:
    role: str
    payload: tuple | str | bytes | None


@dataclass(frozen=True, slots=True)
class Expected:
    location: Location
    item: Item


def _expected(ready, chapter, front):
    for block, depth, quoted in walk_blocks(chapter.blocks):
        location = block.location
        target = ready.semantics.numbers.get(location)
        label = target.display if target else ""
        below = None
        if isinstance(block, CaptionedBlock) and target:
            settings = caption_settings(block, ready.profile)
            caption = _source_text(ready, block.caption, label + settings.separator)
            if settings.above:
                yield Expected(location, Item(target.kind.caption_style, caption))
            else:
                below = caption
        if isinstance(block, Heading):
            yield Expected(location, Item(heading_style(block, front), _source_text(ready, block.content)))
        elif isinstance(block, Paragraph):
            yield Expected(
                location,
                Item(
                    style_names.paragraph_role(depth, quoted),
                    _source_text(ready, block.content),
                ),
            )
        elif isinstance(block, CodeBlock):
            yield Expected(location, Item("code", block.text))
        elif isinstance(block, Table):
            rows = tuple(_source_rows(ready, block))
            yield Expected(location, Item("table", rows))
        elif isinstance(block, Equation):
            yield Expected(location, Item(style_names.EQUATION, _equation_parts(ready, block, label)))
        elif isinstance(block, Figure):
            if block.path:
                yield Expected(location, Item("image", sha256(ready.resources.images[location].data).digest()))
            elif placeholder := ready.profile.figures.placeholder:
                yield Expected(location, Item("paragraph", (placeholder,)))
        elif isinstance(block, Bibliography):
            if heading := ready.profile.references.heading.strip():
                yield Expected(location, Item(REFERENCES_HEADING, (heading,)))
            for entry in block.entries:
                yield Expected(entry.location, Item(style_names.REFERENCES, (entry.text,)))
        if below is not None:
            yield Expected(location, Item(target.kind.caption_style, below))


def _word_text(element):
    text = "".join(node.text or "" for node in element.iter(qn("w:t")))
    return _compact(text), tuple(_math(node) for node in element.iter(qn("m:oMath")))


def _actual(elements, code_style, paragraph_roles, images, references):
    for element in elements:
        if element.tag == qn("w:tbl"):
            code = is_code_table(element, code_style)
            role = style_names.CODE if code else style_names.TABLE_TEXT
            if any(paragraph_roles.get(p.style) != role for p in element.iter(qn("w:p")) if p.text):
                yield Item("unexpected cell style", None)
                continue
            if code:
                if len(element.tr_lst) != 1 or len(element.tr_lst[0].tc_lst) != 1:
                    yield Item("code", None)
                else:
                    yield Item("code", "\n".join(p.text for p in element.tr_lst[0].tc_lst[0].p_lst))
            else:
                yield Item(
                    "table",
                    tuple(
                        (
                            before,
                            after,
                            tuple((geometry, _tokens(_word_parts(cell, references))) for geometry, cell in cells),
                        )
                        for before, after, cells in physical_rows(element)
                    ),
                )
        else:
            for image in picture_blips(element):
                yield Item("image", images.get(image.get(qn("r:embed"))))
            parts = _tokens(_word_parts(element, references))
            if parts:
                yield Item(paragraph_roles.get(element.style, "paragraph"), parts)


def _title_blocks(ready, document, blocks, visible, location, issues):
    if ready.resources.cover_docx:
        return set()
    source = ready.cover or ready.manuscript.chapters[0]
    title_styles = (style_names.COVER_TITLE, style_names.COVER_SUBTITLE) if ready.cover else ("Title", "Subtitle")
    expected: list[tuple[str, str | tuple[str, str]]] = []
    if ready.resources.cover_logo is not None:
        expected.append((style_names.COVER_LOGO, ""))
    for style, text in zip(title_styles, (source.title, source.subtitle), strict=True):
        if text:
            expected.append((style, text))
    if ready.cover:
        expected.extend((style_names.COVER_FIELD, field) for field in ready.cover.fields)

    covered = set()
    for index, (style, text) in enumerate(expected):
        block = blocks[visible[index]] if index < len(visible) else None
        p = WordParagraph(block, document) if block is not None and block.tag == qn("w:p") else None
        logo = style == style_names.COVER_LOGO
        if (
            p is None
            or block is None
            or p.style is None
            or p.style.name != style
            or (isinstance(text, str) and p.text != text)
            or (logo and _word_text(block) != ("", ()))
        ):
            issues.append(Diagnostic(location, f"Missing or incorrect opening paragraph: {style}", "DOCX_SOURCE_TITLE"))
            break
        if logo and (issue := compare_minimal_logo(ready.resources.cover_logo, p, location)):
            issues.append(issue)
        if isinstance(text, tuple):
            label, value = text
            prefix = label + "  "
            # Only an unfilled field may acquire a new value in Word.
            if not p.text.startswith(prefix) or (value and p.text != prefix + value):
                issues.append(
                    Diagnostic(
                        location,
                        f"Generated cover field '{label}' differs from the manifest",
                        "DOCX_COVER_CONTENT_MISMATCH",
                    )
                )
        covered.add(visible[index])
    return covered


def _toc_math_matches(actual, expected):
    # Word can flatten structured OMML to plain math runs in a TOC result.
    if actual == expected:
        return True
    chars = (token for token in expected if isinstance(token, str))
    return actual == (("open", "oMath"), *chars, ("close", "oMath"))


def _toc_entry_matches(ready, entry, paragraph):
    level, source = entry
    if isinstance(source, Heading):
        parts = _source_text(ready, source.content)
        title = _compact("".join(t for t in parts if isinstance(t, str)))
        formulas = tuple(t for t in parts if isinstance(t, tuple) and t[0] != "REF")
    else:
        title, formulas = _compact(ready.profile.references.heading), ()
    # Word prefixes the heading number, then separates the page with the final tab.
    text, sep, page = paragraph.text.rpartition("\t")
    actual = _word_text(paragraph._p)[1]
    return (
        paragraph.style.name.casefold() == f"toc {level}"
        and sep
        and page.strip().isdecimal()
        and _compact(text).endswith(title)
        and len(actual) == len(formulas)
        and all(_toc_math_matches(a, b) for a, b in zip(actual, formulas, strict=True))
    )


def _generated_blocks(ready, document, blocks, starts, story, issues):
    visible = [i for i, block in enumerate(blocks) if _has_content(block)]
    location = Location(ready.manuscript.path)
    covered = _title_blocks(ready, document, blocks, visible, location, issues)
    contents = ready.profile.contents
    if contents.enabled:
        for field in story.tocs:
            first = bisect_right(starts, field.start) - 1
            if first <= max(covered, default=-1) or blocks[first].tag != qn("w:p"):
                issues.append(
                    Diagnostic(
                        location,
                        "Place the TOC field in its own paragraph after the title or cover",
                        "DOCX_TOC_MISSING",
                    )
                )
                continue
            if contents.title.strip():
                previous = bisect_right(visible, first - 1) - 1
                block = blocks[visible[previous]] if previous >= 0 else None
                title = WordParagraph(block, document) if block is not None and block.tag == qn("w:p") else None
                if (
                    title
                    and title.style
                    and title.style.name == style_names.CONTENTS_TITLE
                    and title.text == contents.title
                ):
                    covered.add(visible[previous])
                else:
                    issues.append(Diagnostic(location, "Missing or incorrect TOC heading", "DOCX_SOURCE_TITLE"))
            _check_toc_entries(
                ready, document, blocks, range(first, bisect_right(starts, field.end)), field, story, covered, issues
            )
    return covered


def _check_toc_entries(ready, document, blocks, indexes, field, story, covered, issues):
    location = Location(ready.manuscript.path)
    entries = ready.semantics.toc_entries
    ordinal = 0
    placeholder = False
    for i in indexes:
        block = blocks[i]
        if block.tag != qn("w:p") or not _has_content(block):
            continue
        if any(
            node.tag in _OBJECTS - {qn("m:oMath")} or not field.contains_result(story.positions[node])
            for node in block.iter(*_OBJECTS, qn("w:t"))
        ):
            continue
        para = WordParagraph(block, document)
        if i == indexes.start and _word_text(block) == (TOC_PLACEHOLDER, ()):
            placeholder = True
        elif (para.style and para.style.name or "").casefold() in _TOC_STYLES:
            if ordinal >= len(entries) or not _toc_entry_matches(ready, entries[ordinal], para):
                at = entries[ordinal][1].location if ordinal < len(entries) else location
                issues.append(
                    Diagnostic(at, f"TOC entry {ordinal + 1} differs in level, title or equation", "DOCX_TOC_ENTRY")
                )
            ordinal += 1
        else:
            continue
        covered.add(i)
    if (placeholder and ordinal) or (not placeholder and ordinal != len(entries)):
        issues.append(Diagnostic(location, "TOC entry count differs from the source", "DOCX_TOC_ENTRY"))


_TOC_STYLES = {f"toc {level}" for level in range(1, 10)}
_OBJECTS = {qn(tag) for tag in ("w:drawing", "w:pict", "w:object", "w:sym", "w:noBreakHyphen", "m:oMath")}
_UNSUPPORTED = tuple(qn(tag) for tag in ("w:altChunk", "w:sym", "w:noBreakHyphen", "w:object", "w:pict"))


@dataclass(frozen=True)
class ReportView:
    roots: tuple
    blocks: tuple
    cover_failed: bool


def _unsupported_content(roots):
    # inner_content_elements only exposes direct paragraphs and tables. A
    # block-level content control can otherwise hide an entire extra chapter.
    # External cover text, including non-breaking hyphens, is checked separately.
    for block in roots:
        if block.tag not in (qn("w:p"), qn("w:tbl"), qn("w:sectPr")) and _has_content(block):
            return block
        for drawing in block.iter(qn("w:drawing")):
            if (
                block.tag == qn("w:tbl")
                or len(drawing) != 1
                or len(drawing.xpath("./wp:inline/a:graphic/a:graphicData/pic:pic/pic:blipFill/a:blip")) != 1
            ):
                return drawing
        if (node := next(block.iter(*_UNSUPPORTED), None)) is not None:
            return node
    return None


def _has_content(block):
    if block.tag == qn("w:tbl"):
        return True
    for node in block.iter(*_OBJECTS, qn("w:t"), qn("m:t")):
        if node.tag not in (qn("w:t"), qn("m:t")) or (node.text or "").strip():
            return True
    return False


def _chapter_range(blocks, starts, positions, match):
    # A bookmark inside a cell includes the enclosing table as a whole.
    first = bisect_right(starts, match.start)
    if first and any(positions[node] == match.start for node in blocks[first - 1].iter(qn("w:bookmarkStart"))):
        first -= 1
    end = bisect_right(starts, match.end)
    return first, end


def _first_difference(expected_items, actual_items, location):
    for ordinal, (wanted, found) in enumerate(zip_longest(expected_items, actual_items)):
        if wanted is None or wanted.item != found:
            code = "DOCX_SOURCE_CHAPTER_CONTENT"
            if ordinal == 0 and found is None:
                code = "DOCX_SOURCE_CHAPTER_EMPTY"
            expected = wanted.item.role if wanted else "end of chapter"
            observed = found.role if found else "end of chapter"
            reason = (
                f"expected {expected}, found {observed}"
                if expected != observed
                else f"{expected} differs from the source"
            )
            return Diagnostic(wanted.location if wanted else location, f"Chapter item {ordinal + 1}: {reason}", code)
    return None


def _outline_issue(document, blocks, paragraph_roles, location):
    style_levels = {
        style.style_id: levels[0]
        for style in document.styles
        if (levels := style.element.xpath("./w:pPr/w:outlineLvl/@w:val"))
    }
    for block in blocks:
        if block.tag != qn("w:p"):
            continue
        role = paragraph_roles.get(block.style, "")
        expected = str(int(role[-1]) - 1) if role.startswith("Heading ") else "9"
        levels = block.xpath("./w:pPr/w:outlineLvl/@w:val") or [style_levels.get(block.style, "9")]
        if levels != [expected]:
            return Diagnostic(location, "Outline level differs from heading role", "DOCX_SOURCE_OUTLINE")
    return None


def _heading_issues(ready, chapter, front, region, roles, bookmarks, positions):
    headings = [block for block in chapter.blocks if isinstance(block, Heading)]
    styles = {heading_style(block, front) for block in headings}
    paragraphs = (p for p in region if p.tag == qn("w:p") and roles.get(p.style) in styles)
    for block in headings:
        para = next(paragraphs, None)
        key = bookmark_name(ready.semantics.heading_anchors[block.location]).casefold()
        anchor = bookmarks.get(key)
        if (
            para is None
            or anchor is None
            or not (positions[para] < anchor.start < anchor.end <= max(positions[n] for n in para.iter()))
            or any(
                not anchor.start < positions[n] < anchor.end
                for n in para.iter(qn("w:t"), qn("m:t"))
                if (n.text or "").strip()
            )
        ):
            yield Diagnostic(
                block.location, "Heading bookmark differs from the source heading", "DOCX_SOURCE_HEADING_TARGET"
            )


def compare_chapters(ready, document, story: StoryIndex, code_style, report: ReportView):
    bookmarks, positions = story.bookmarks, story.positions
    manuscript = ready.manuscript
    paragraph_roles = style_names.paragraph_roles(document.styles)
    numbering = NumberingAudit(document)
    # Field order and target names are checked separately in compare_fields.
    references = {story.nodes[f.start] for f in story.instructions if f.kind == "REF"}
    checks = _ChapterChecks(paragraph_roles, numbering, code_style, references)
    blocks = report.blocks
    starts = [positions[block] for block in blocks]
    issues: list[Diagnostic] = []
    covered = _generated_blocks(ready, document, blocks, starts, story, issues)
    if (unsupported := _unsupported_content(report.roots)) is not None:
        issues.append(
            Diagnostic(
                Location(manuscript.path),
                f"Cannot compare element {unsupported.tag.rsplit('}', 1)[-1]} with the source",
                "DOCX_SOURCE_UNSUPPORTED_CONTENT",
            )
        )
    if issue := _outline_issue(document, blocks, paragraph_roles, Location(manuscript.path)):
        issues.append(issue)
    matched = []
    count = 0
    initial = len(issues)
    for index, chapter in enumerate(manuscript.chapters):
        if not chapter.has_content:
            continue
        count += 1
        location = Location(chapter.path)
        name = chapter_bookmark(manuscript.path, chapter.path).casefold()
        match = bookmarks.get(name)
        if match is None:
            issues.append(
                Diagnostic(
                    location,
                    "Cannot locate the entire chapter in the DOCX",
                    "DOCX_SOURCE_CHAPTER_MISSING",
                    "Rebuild with the current version or restore deleted chapters.",
                )
            )
            continue
        first, end = _chapter_range(blocks, starts, positions, match)
        covered.update(range(first, end))
        region = blocks[first:end]
        front = index < manuscript.front_count
        issues.extend(_chapter_issues(ready, chapter, front, region, match, story, checks))
        matched.append((chapter, match))
    issues.extend(_order_issues(ready, story, matched))
    failed = {issue.location.path for issue in issues[initial:]}.intersection(manuscript.sources)
    counts = {"expected_chapters": count, "matched_chapters": count - len(failed)}
    if not report.cover_failed and len(matched) == count:
        issues.extend(_residual_issues(ready, story, blocks, covered, issues))
    return counts, issues


@dataclass(frozen=True)
class _ChapterChecks:
    roles: dict
    numbering: NumberingAudit
    code_style: str | None
    references: set


def _chapter_issues(ready, chapter, front, region, match, story, checks):
    location = Location(chapter.path)
    body_start = story.body_start
    issues = []
    issues.extend(_heading_issues(ready, chapter, front, region, checks.roles, story.bookmarks, story.positions))
    issues.extend(checks.numbering.compare(region, checks.roles, chapter, ready.profile, front))
    actual = _actual(region, checks.code_style, checks.roles, story.images, checks.references)
    expected = _expected(ready, chapter, front)
    if difference := _first_difference(expected, actual, location):
        issues.append(difference)
    if body_start and (match.start < body_start.start) != front:
        issues.append(
            Diagnostic(location, "Chapter misplaced between front matter and body", "DOCX_SOURCE_CHAPTER_REGION")
        )
    return issues


def _order_issues(ready, story, matched):
    manuscript = ready.manuscript
    body_start = story.body_start
    issues = []
    if ready.profile.contents.enabled:
        front_end = max((mark.end for ch, mark in matched if ch in manuscript.front_chapters), default=-1)
        for field in story.tocs:
            assert field.end is not None  # StoryIndex.tocs contains only complete fields.
            if field.start <= front_end or (body_start and field.end >= body_start.start):
                issues.append(
                    Diagnostic(
                        Location(manuscript.path),
                        "The TOC must follow front matter chapters and precede the body",
                        "DOCX_TOC_MISSING",
                    )
                )
    ordered = sorted(matched, key=lambda item: item[1].start)
    for index, ((chapter, _), (observed, _)) in enumerate(zip(matched, ordered, strict=True)):
        overlaps = index > 0 and ordered[index - 1][1].end >= ordered[index][1].start
        if chapter != observed or overlaps:
            issues.append(
                Diagnostic(
                    Location(chapter.path),
                    "Chapter order or boundaries differ from the manifest",
                    "DOCX_SOURCE_CHAPTER_ORDER",
                )
            )
    return issues


def _residual_issues(ready, story, blocks, covered, issues):
    manuscript = ready.manuscript
    # Missing boundaries make the residual range ambiguous.
    if any(i.code == "DOCX_SOURCE_TITLE" for i in issues) or (ready.profile.contents.enabled and not story.tocs):
        return
    for index, block in enumerate(blocks):
        if index not in covered and _has_content(block):
            yield Diagnostic(
                Location(manuscript.path),
                f"Block {index + 1} lies outside all chapters",
                "DOCX_SOURCE_CONTENT_OUTSIDE_CHAPTER",
            )
            break
    return
