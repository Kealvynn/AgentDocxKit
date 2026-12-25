"""Compare the delivered first section with the prepared external cover."""

from hashlib import sha256
from io import BytesIO
from itertools import zip_longest

from docx.oxml.ns import qn
from PIL import Image, ImageSequence

from .audit_package import section_references
from .cover_docx import inspect_cover_story
from .diagnostics import Diagnostic, Location
from .word_xml import chapter_bookmark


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
    blips = paragraph._p.xpath(".//a:blip")
    if len(blips) != 1 or not _same_picture(logo.data, _image(paragraph.part, blips[0])):
        return _mismatch(location, "自动封面校标与清单图片不符")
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
            yield "文字", "".join(text)
            text.clear()
            yield "图片", _image(part, el)
    yield "文字", "".join(text)


def _items(block, part, position=""):
    if block.tag == qn("w:p"):
        yield "段落", None, position
        for kind, value in _paragraph(block, part):
            yield kind, value, position
    else:
        yield "表格", len(block.xpath("./w:tblGrid/w:gridCol")), position
        for number, row in enumerate(block.tr_lst, 1):
            line = f"{position}第 {number} 行"
            yield "行", (row.grid_before, row.grid_after), line
            column = row.grid_before + 1
            for cell in row.tc_lst:
                at = f"{line}第 {column} 列"
                column += cell.grid_span
                merges = []
                for kind in ("vMerge", "hMerge"):
                    merge = cell.find(f"{qn('w:tcPr')}/{qn('w:' + kind)}")
                    merges.append(merge.get(qn("w:val"), "continue") if merge is not None else None)
                yield "单元格", (cell.grid_span, *merges), at
                for child in cell:
                    if child.tag in (qn("w:p"), qn("w:tbl")):
                        yield from _items(child, part, at)
        yield "表尾", None, position


def _difference(source, expected, part, actual):
    for number, (left, right) in enumerate(zip_longest(expected, actual), 1):
        if left is None or right is None:
            return f"第 {number} 块" + ("多出内容" if left is None else "缺失")
        for a, b in zip_longest(_items(left, source), _items(right, part)):
            at = f"第 {number} 块{(a or b)[2]}"
            if a is None or b is None or a[0] != b[0]:
                return f"{at}结构或图片位置不符"
            equal = _same_picture(a[1], b[1]) if a[0] == "图片" else a[1] == b[1]
            if not equal:
                return f"{at}的{a[0]}与源封面不符"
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
    if len(blocks) == 1 and blocks[0].tag == qn("w:p") and list(_paragraph(blocks[0], part)) == [("文字", "")]:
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
            name = right.partname if right else "缺少部件"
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
                    f"第 {i} 节 {kind} {variant} 沿用封面 {part.partname}",
                    "DOCX_COVER_INHERITANCE",
                    "断开与封面节的链接或重新构建",
                )


def _mismatch(location, reason):
    return Diagnostic(location, reason, "DOCX_COVER_CONTENT_MISMATCH", "核对源封面并重新构建，避免直接修改成品")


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
        return 0, [
            Diagnostic(
                location,
                "/word/document.xml 首节边界缺失、未另页或与章节、目录、正文起点重叠",
                "DOCX_COVER_MISSING",
                "恢复独立封面节及正文起点书签",
            )
        ]
    body = document.element.body
    roots = body[: body.index(boundary) + 1]
    blocks = _blocks(roots)
    issues = list(inspect_cover_story(document, document.part, location, roots))
    if list(_paragraph(boundary, document.part)) != [("文字", "")]:
        issues.append(_mismatch(location, "/word/document.xml 封面分节段落含额外内容"))
    diff = _difference(src.part, _blocks(src.element.body), document.part, blocks[:-1])
    if diff:
        issues.append(_mismatch(location, f"/word/document.xml {diff}"))
    expected, actual = src.sections[0], document.sections[0]
    for label, fields in (
        ("纸张尺寸", ("page_width", "page_height")),
        ("纸张方向", ("orientation",)),
        ("页边距", ("top_margin", "bottom_margin", "left_margin", "right_margin", "gutter")),
        ("页眉页脚距离", ("header_distance", "footer_distance")),
        ("首页页眉页脚设置", ("different_first_page_header_footer",)),
    ):
        if any(getattr(expected, field) != getattr(actual, field) for field in fields):
            issues.append(_mismatch(location, f"/word/document.xml 首节{label}不符"))
    if document.sections[0]._sectPr.xpath('./w:pgNumType[@w:start and @w:start!="1"]'):
        issues.append(_mismatch(location, "/word/document.xml 封面起始页码不符"))
    issues.extend(_headers(src, document, location))
    return (0 if issues else len(blocks)), issues
