"""Compare the delivered first section with the prepared external cover."""

from hashlib import sha256
from io import BytesIO
from itertools import zip_longest

from docx.oxml.ns import qn
from PIL import Image, ImageSequence

from agentdocxkit.diagnostics import Diagnostic, Location
from agentdocxkit.domain.conventions import chapter_bookmark
from agentdocxkit.ooxml.cover import inspect_cover_story
from agentdocxkit.ooxml.package import physical_rows, picture_blips, section_references


def _pixels(blob):
    with Image.open(BytesIO(blob)) as image:
        return tuple(
            (frame.size, sha256(frame.convert("RGBA").tobytes()).digest()) for frame in ImageSequence.Iterator(image)
        )


def _image(part, element):
    rel = part.rels.get(element.get(qn("r:embed")))
    if rel is None or rel.is_external:
        return None
    return rel.target_part.blob


def _same_picture(expected, actual):
    if not expected or not actual:
        return False
    if expected == actual:
        return True
    try:
        return _pixels(expected) == _pixels(actual)
    except (Image.DecompressionBombError, OSError, ValueError, SyntaxError):
        return False


def compare_minimal_logo(logo, paragraph, location):
    blips = list(picture_blips(paragraph._p))
    if len(blips) != 1 or not _same_picture(logo.data, _image(paragraph.part, blips[0])):
        return _mismatch(location, "Generated cover logo differs from the manifest image")
    return None


def _paragraph(p, part):
    # Run boundaries and proofing marks have no bearing on the displayed text.
    text = []
    for el in p.iter():
        if el.tag == qn("w:t"):
            text.append(el.text or "")
        elif el.tag == qn("w:tab") and el.getparent().tag == qn("w:r"):
            text.append("\t")
        elif el.tag in (qn("w:br"), qn("w:cr")):
            text.append("\f" if el.get(qn("w:type")) == "column" else "\n")
        elif el.tag == qn("w:noBreakHyphen"):
            text.append("\u2011")
        elif el.tag == qn("w:softHyphen"):
            text.append("\u00ad")
        elif el.tag == qn("a:blip"):
            yield "text", "".join(text)
            text.clear()
            yield "image", _image(part, el)
    yield "text", "".join(text)


def _items(block, part, position=""):
    if block.tag == qn("w:p"):
        yield "paragraph", None, position
        for kind, value in _paragraph(block, part):
            yield kind, value, position
    else:
        yield "table", len(block.xpath("./w:tblGrid/w:gridCol")), position
        for number, (before, after, cells) in enumerate(physical_rows(block), 1):
            line = f"{position} row {number}"
            yield "row", (before, after), line
            column = before + 1
            for geometry, cell in cells:
                at = f"{line} column {column}"
                column += geometry[0]
                yield "cell", geometry, at
                for child in cell:
                    if child.tag in (qn("w:p"), qn("w:tbl")):
                        yield from _items(child, part, at)
        yield "end of table", None, position


def _difference(source, expected, part, actual):
    for number, (left, right) in enumerate(zip_longest(expected, actual), 1):
        if left is None or right is None:
            return f"block {number} " + ("extra content" if left is None else "missing")
        for a, b in zip_longest(_items(left, source), _items(right, part)):
            at = f"block {number}{(a or b)[2]}"
            if a is None or b is None or a[0] != b[0]:
                return f"{at} structure or image position differs"
            equal = _same_picture(a[1], b[1]) if a[0] == "image" else a[1] == b[1]
            if not equal:
                return f"{at} {a[0]} differs from the source cover"
    return None


def _bindings(doc, section):
    return {
        (kind, variant): target
        for kind, variant, _, target in section_references(doc, section._sectPr)
        if target is not None
    }


def _blocks(root):
    return [e for e in root if e.tag in (qn("w:p"), qn("w:tbl"))]


def _header_blocks(part):
    if part is None:
        return []
    blocks = _blocks(part.element)
    # Word can materialize empty header/footer stories when saving.
    if len(blocks) == 1 and blocks[0].tag == qn("w:p") and list(_paragraph(blocks[0], part)) == [("text", "")]:
        return []
    return blocks


def _headers(src, doc, location):
    wanted = _bindings(src, src.sections[0])
    actual = _bindings(doc, doc.sections[0])
    for part in dict.fromkeys(actual.values()):
        yield from inspect_cover_story(doc, part, location)
    for key in sorted(wanted.keys() | actual.keys()):
        left, right = wanted.get(key), actual.get(key)
        reason = _difference(left, _header_blocks(left), right, _header_blocks(right))
        if reason:
            name = right.partname if right else "missing part"
            yield _mismatch(location, f"{key[0]} {key[1]} ({name}) {reason}")
    # Preserve omitted bindings across the entire inheritance chain.
    effective = actual.copy()
    private = {part for part in actual.values() if _header_blocks(part)}
    for i, section in enumerate(list(doc.sections)[1:], 2):
        effective.update(_bindings(doc, section))
        for (kind, variant), part in effective.items():
            if part in private:
                yield Diagnostic(
                    location,
                    f"Section {i} {kind} {variant} inherits cover part {part.partname}",
                    "DOCX_COVER_INHERITANCE",
                    "Unlink the cover section or rebuild",
                )


def _mismatch(location, reason):
    return Diagnostic(
        location,
        reason,
        "DOCX_COVER_CONTENT_MISMATCH",
        "Check the source cover and rebuild instead of editing the output directly",
    )


def _boundary(document, ready, story):
    if len(document.sections) < 2 or not story.body_start:
        return None
    section = document.sections[0]._sectPr
    ends = document.element.body.xpath("./w:p[w:pPr/w:sectPr]")
    if not ends or ends[0].pPr.sectPr is not section:
        return None
    if document.sections[1]._sectPr.xpath('./w:type[not(@w:val="nextPage")]'):
        return None
    boundary = ends[0]
    end = max(story.positions[n] for n in boundary.iter())
    if story.body_start.start <= end or any(f.kind == "TOC" and f.start <= end for f in story.instructions):
        return None
    for ch in ready.manuscript.chapters:
        mark = story.bookmarks.get(chapter_bookmark(ready.manuscript.path, ch.path).casefold())
        if mark and mark.start <= end:
            return None
    return boundary


def compare_cover(document, ready, story):
    cover = ready.resources.cover_docx
    src = cover.document
    location = Location(cover.path)
    boundary = _boundary(document, ready, story)
    if boundary is None:
        return None, [
            Diagnostic(
                location,
                "/word/document.xml first section boundary missing, on the same page or overlapping a chapter, TOC or body start",
                "DOCX_COVER_MISSING",
                "Restore the separate cover section and body start bookmark",
            )
        ]
    body = document.element.body
    roots = body[: body.index(boundary) + 1]
    blocks = _blocks(roots)
    issues = list(inspect_cover_story(document, document.part, location, roots))
    if document.element.find(qn("w:background")) is not None:
        issues.append(_mismatch(location, "Unexpected document background"))
    if list(_paragraph(boundary, document.part)) != [("text", "")]:
        issues.append(_mismatch(location, "/word/document.xml extra content in the cover section break paragraph"))
    diff = _difference(src.part, _blocks(src.element.body), document.part, blocks[:-1])
    if diff:
        issues.append(_mismatch(location, f"/word/document.xml {diff}"))
    expected, actual = src.sections[0], document.sections[0]
    for label, fields in (
        ("paper size", ("page_width", "page_height")),
        ("orientation", ("orientation",)),
        ("margins", ("top_margin", "bottom_margin", "left_margin", "right_margin", "gutter")),
        ("header or footer distance", ("header_distance", "footer_distance")),
        ("first-page header or footer settings", ("different_first_page_header_footer",)),
    ):
        if any(getattr(expected, field) != getattr(actual, field) for field in fields):
            issues.append(_mismatch(location, f"/word/document.xml first section {label} mismatch"))
    if document.sections[0]._sectPr.xpath('./w:pgNumType[@w:start and @w:start!="1"]'):
        issues.append(_mismatch(location, "/word/document.xml incorrect cover starting page number"))
    issues.extend(_headers(src, document, location))
    return (None if issues else (boundary, len(blocks) - 1)), issues
