"""Compare ordered source content with the actual paragraphs and tables in each chapter."""

from bisect import bisect_right
from hashlib import sha256
from itertools import zip_longest

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph as WordParagraph

from .diagnostics import Diagnostic, Location
from .model import Bibliography, CodeBlock, Equation, Figure, Heading, Paragraph, Table, walk_blocks
from .numbered import NUMBERED_BLOCKS
from .word_styles import BODY_HEADING, FRONT_ENTRY, FRONT_HEADING, REFERENCES_HEADING, heading_style
from .word_xml import chapter_bookmark


_MATH_OPERATORS = {qn(f"m:{tag}") for tag in ("f", "rad", "sSub", "sSup", "sSubSup", "nary", "m", "d", "eqArr")}


def _compact(text):
    return "".join(text.split())


def _math(element):
    # Word splits runs on save. Keep the mathematical text and structural operators.
    shapes = tuple(node.tag for node in element.iter() if node.tag in _MATH_OPERATORS)
    text = "".join(node.text or "" for node in element.iter(qn("m:t")))
    return shapes, _compact(text).replace("ℓ", "l")  # Word rewrites script ell on save.


def _source_text(ready, spans, prefix=""):
    text = [prefix]
    formulas = []
    for span in spans:
        if span.children:
            nested, maths = _source_text(ready, span.children)
            text.append(nested)
            formulas.extend(maths)
        elif span.kind == "math":
            formulas.append(_math(ready.math[span.text]))
        elif span.kind == "ref":
            text.append(ready.targets[span.text].display)
        elif span.kind in {"text", "code"}:
            text.append(span.text)
    return _compact("".join(text)), tuple(formulas)


def _expected(ready, chapter, front):
    for block, depth in walk_blocks(chapter.blocks):
        location = block.location
        target = ready.numbers.get(location)
        label = target.display if target else ""
        below = None
        if isinstance(block, (Figure, Table, CodeBlock)) and target:
            settings = getattr(ready.profile, target.kind.profile_section)
            caption = _source_text(ready, block.caption, label + settings.separator)
            if settings.position == "above":
                yield location, "题注", caption
            else:
                below = caption
        if isinstance(block, Heading):
            yield location, heading_style(block, front), _source_text(ready, block.content)
        elif isinstance(block, Paragraph):
            yield location, "列表" if depth else "段落", _source_text(ready, block.content)
        elif isinstance(block, CodeBlock):
            yield location, "代码", block.text
        elif isinstance(block, Table):
            yield location, "表格", tuple(tuple(_source_text(ready, cell) for cell in row) for row in block.rows)
        elif isinstance(block, Equation):
            yield location, "段落", (_compact(label), (_math(ready.math[block.latex]),))
        elif isinstance(block, Figure):
            if block.path:
                yield location, "图片", sha256(ready.images[location]).digest()
            elif placeholder := _compact(ready.profile.figures.placeholder):
                yield location, "段落", (placeholder, ())
        elif isinstance(block, Bibliography):
            if heading := _compact(ready.profile.references.heading):
                yield location, REFERENCES_HEADING, (heading, ())
            for entry in block.entries:
                yield entry.location, "段落", (_compact(ready.numbers[entry.location].display + entry.text), ())
        if below is not None:
            yield location, "题注", below


def _word_text(element):
    text = "".join(node.text or "" for node in element.iter(qn("w:t")))
    return _compact(text), tuple(_math(node) for node in element.iter(qn("m:oMath")))


def _actual(elements, code_style, paragraph_roles, images):
    for element in elements:
        if element.tag == qn("w:tbl"):
            if code_style and element.find(qn("w:tblPr")) is not None and element.tblStyle_val == code_style:
                if len(element.tr_lst) != 1 or len(element.tr_lst[0].tc_lst) != 1:
                    yield "代码", None
                else:
                    yield "代码", "\n".join(p.text for p in element.tr_lst[0].tc_lst[0].p_lst)
            else:
                yield "表格", tuple(tuple(_word_text(cell) for cell in row.tc_lst) for row in element.tr_lst)
        else:
            for image in element.iter(qn("a:blip")):
                yield "图片", images.get(image.get(qn("r:embed")))
            text, formulas = _word_text(element)
            if text or formulas:
                yield paragraph_roles.get(element.style, "段落"), (text, formulas)


def _generated_blocks(ready, document, blocks, starts, fields, issues):
    source = ready.cover or ready.manuscript
    location = Location(ready.manuscript.path)
    prefix = "ADK Cover " if ready.cover else ""
    expected = []
    if ready.cover_logo is not None:
        expected.append(("ADK Cover Logo", ""))
    for style, text in (("Title", source.title), ("Subtitle", source.subtitle)):
        if text:
            expected.append((prefix + style, text.replace("\r\n", "\n")))
    if ready.cover:
        expected.extend(("ADK Cover Field", None) for _ in ready.cover.fields)

    covered = set()
    visible = [i for i, block in enumerate(blocks) if _has_content(block)]
    for index, (style, text) in enumerate(expected):
        block = blocks[visible[index]] if index < len(visible) else None
        p = WordParagraph(block, document) if block is not None and block.tag == qn("w:p") else None
        logo = style == "ADK Cover Logo"
        if (p is None or p.style.name != style or (text is not None and p.text != text)
                or (logo and (len(list(block.iter(qn("a:blip")))) != 1 or _word_text(block) != ("", ())))):
            issues.append(Diagnostic(location, f"文首缺少或不匹配的段落：{style}", "DOCX_SOURCE_TITLE"))
            break
        covered.add(visible[index])

    contents = ready.profile.contents
    if contents.enabled:
        for field in fields:
            if field.kind != "TOC" or field.end is None:
                continue
            first = bisect_right(starts, field.start) - 1
            if contents.title.strip():
                previous = bisect_right(visible, first - 1) - 1
                block = blocks[visible[previous]] if previous >= 0 else None
                title = WordParagraph(block, document) if block is not None and block.tag == qn("w:p") else None
                if title and title.style.name == "ADK Contents Title" and title.text == contents.title:
                    covered.add(visible[previous])
                else:
                    issues.append(Diagnostic(location, "目录标题缺失或不符", "DOCX_SOURCE_TITLE"))
            for i in range(max(first, 0), bisect_right(starts, field.end)):
                block = blocks[i]
                if block.tag != qn("w:p") or any(node.tag in _OBJECTS for node in block.iter()):
                    continue
                p = WordParagraph(block, document)
                if p.style.name.casefold() in _TOC_STYLES or (
                    i == first and _word_text(block) == ("请在Word中更新目录", ())
                ):
                    covered.add(i)
    return covered


_TOC_STYLES = {f"toc {level}" for level in range(1, 10)}
_OBJECTS = {qn(tag) for tag in ("w:drawing", "w:pict", "w:object", "w:sym", "w:noBreakHyphen", "m:oMath")}


def _has_content(block):
    if block.tag == qn("w:tbl"):
        return True
    for node in block.iter(*_OBJECTS, qn("w:t"), qn("m:t")):
        if node.tag not in (qn("w:t"), qn("m:t")) or (node.text or "").strip():
            return True
    return False


def compare_chapters(ready, document, bookmarks, positions, body_start, code_style, images, fields):
    manuscript = ready.manuscript
    styles = document.styles
    roles = {kind.caption_style: "题注" for kind in NUMBERED_BLOCKS.values() if kind.caption_style}
    for prefix in ("Heading", BODY_HEADING, FRONT_ENTRY, FRONT_HEADING):
        for level in range(1, 10):
            name = f"{prefix} {level}"
            roles[name] = name
    roles[REFERENCES_HEADING] = REFERENCES_HEADING
    roles["ADK List"] = "列表"
    paragraph_roles = {styles[name].style_id: role for name, role in roles.items() if name in styles}
    # The first/last bookmark may sit inside a table cell. Treat the table as one block.
    blocks = document.element.body.inner_content_elements
    starts = [positions[block] for block in blocks]
    issues = []
    covered = _generated_blocks(ready, document, blocks, starts, fields, issues)
    if next(document.element.body.iter(qn("w:altChunk")), None) is not None:
        issues.append(Diagnostic(Location(manuscript.path), "无法核对外部导入内容 w:altChunk",
                                 "DOCX_SOURCE_UNSUPPORTED_CONTENT"))
    style_levels = {style.style_id: levels[0] for style in styles
                    if (levels := style.element.xpath("./w:pPr/w:outlineLvl/@w:val"))}
    for block in blocks:
        if block.tag != qn("w:p"):
            continue
        role = paragraph_roles.get(block.style, "")
        expected = str(int(role[-1]) - 1) if role.startswith("Heading ") else "9"
        levels = block.xpath("./w:pPr/w:outlineLvl/@w:val") or [style_levels.get(block.style, "9")]
        if levels != [expected]:
            issues.append(Diagnostic(Location(manuscript.path), "段落大纲级别与标题角色不符",
                                     "DOCX_SOURCE_OUTLINE"))
            break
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
            issues.append(Diagnostic(location, "成品找不到该章完整的内容范围", "DOCX_SOURCE_CHAPTER_MISSING",
                                     "用当前版本重新构建，或恢复被删除的章节。"))
            continue
        first = bisect_right(starts, match.start)
        if first and any(positions[node] == match.start for node in blocks[first - 1].iter(qn("w:bookmarkStart"))):
            first -= 1
        end = bisect_right(starts, match.end)
        covered.update(range(first, end))
        actual = _actual(blocks[first:end], code_style, paragraph_roles, images)
        for ordinal, (wanted, found) in enumerate(zip_longest(_expected(ready, chapter, index < manuscript.front_count), actual)):
            if wanted is None or wanted[1:] != found:
                code = "DOCX_SOURCE_CHAPTER_CONTENT"
                if ordinal == 0 and found is None:
                    code = "DOCX_SOURCE_CHAPTER_EMPTY"
                expected = wanted[1] if wanted else "章末"
                observed = found[0] if found else "章末"
                reason = f"预期{expected}，读到{observed}" if expected != observed else f"{expected}内容与源稿不符"
                issues.append(Diagnostic(wanted[0] if wanted else location, f"章内第 {ordinal + 1} 项{reason}", code))
                break
        if body_start and (match.start < body_start.start) != (index < manuscript.front_count):
            issues.append(Diagnostic(location, "成品章节位于错误的前置页或正文范围", "DOCX_SOURCE_CHAPTER_REGION"))
        matched.append((chapter, match))
    ordered = sorted(matched, key=lambda item: item[1].start)
    for index, ((chapter, match), (observed, _)) in enumerate(zip(matched, ordered, strict=True)):
        overlaps = index > 0 and ordered[index - 1][1].end >= ordered[index][1].start
        if chapter != observed or overlaps:
            issues.append(Diagnostic(Location(chapter.path), "成品章节的顺序或内容边界与清单不符",
                                     "DOCX_SOURCE_CHAPTER_ORDER"))
    failed = {issue.location.path for issue in issues[initial:]}
    counts = {"expected_chapters": count, "matched_chapters": count - len(failed)}
    # Missing boundaries make the residual range ambiguous.
    if (len(matched) != count or any(i.code == "DOCX_SOURCE_TITLE" for i in issues)
            or (ready.profile.contents.enabled and not any(f.kind == "TOC" and f.end is not None for f in fields))):
        return counts, issues
    for index, block in enumerate(blocks):
        if index not in covered and _has_content(block):
            issues.append(Diagnostic(Location(manuscript.path), f"文档第 {index + 1} 个块在章节范围外",
                                     "DOCX_SOURCE_CONTENT_OUTSIDE_CHAPTER"))
            break
    return counts, issues
