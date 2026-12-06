"""Read layout and reference evidence directly from an AgentDocKit DOCX."""

from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
import re
from zipfile import BadZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.ns import qn
from lxml.etree import LxmlError

from .diagnostics import Diagnostic, Location
from .pipeline import prepare
from .project import LayoutChecks
from .validate import ReadyDocument
from .word_layout import inspect_layout
from .word_styles import CODE_TABLE_STYLE
from .word_xml import bookmark_name


_FIELD_TOKENS = re.compile(r'"([^"]+)"|(\S+)')
_STORY_TYPES = {CONTENT_TYPE.WML_HEADER, CONTENT_TYPE.WML_FOOTER}


@dataclass(frozen=True)
class AuditResult:
    input: Path
    evidence: dict | None
    diagnostics: tuple[Diagnostic, ...]
    status: int


def audit_document(path: Path, *, source: Path | None = None, profile: Path | None = None,
                   word: bool = False, require_word: bool = False) -> AuditResult:
    location = Location(path.absolute())
    ready = None
    source_diagnostics = ()
    if source is not None:
        prepared, ready = prepare(source, profile=profile)
        source_diagnostics = prepared.diagnostics
        if ready is None:
            return AuditResult(location.path, None, source_diagnostics, prepared.status)
    try:
        document = Document(path)
        evidence, diagnostics = _inspect(document, location, ready)
    except (OSError, BadZipFile, PackageNotFoundError, LxmlError, KeyError, ValueError) as error:
        issue = Diagnostic(location, f"无法读取 DOCX：{error}", "DOCX_READ_FAILED")
        return AuditResult(location.path, None, (*source_diagnostics, issue), 1)
    status = 2 if diagnostics else 0
    evidence["structure_status"] = "failed" if diagnostics else "passed"
    if word or require_word:
        front = (evidence["fields"].get("TOC") or
                 any(name.startswith(("ADK Cover ", "ADK Front ")) for name in evidence["styles"]) or
                 (ready and ready.manuscript.front_sources))
        checks = ready.layout_checks if ready else LayoutChecks()
        layout = inspect_layout(location.path, checks, front_matter=bool(front))
        if layout["status"] in {"passed", "failed"}:
            if ready is not None and ready.profile.contents.enabled:
                _verify_toc(layout, ready)
            if checks.captions_same_page:
                expected = sum(evidence["sequences"].get(kind, 0) for kind in ("Figure", "Table"))
                checked = layout["captions_checked"]
                if checked < expected:
                    layout["issues"].append({"code": "WORD_CAPTION_SOURCE_MISSING", "expected": expected,
                                             "actual": checked})
            if ready is not None:
                _locate_word_issues(layout["issues"], ready.manuscript.sources)
            if any(issue.get("severity") != "warning" for issue in layout["issues"]):
                layout["status"] = "failed"
        evidence["word_layout"] = layout
        if layout["status"] == "failed" or (require_word and layout["status"] == "skipped"):
            status = status or 2
        elif layout["status"] == "error":
            status = status or 1
    return AuditResult(location.path, evidence, (*source_diagnostics, *diagnostics), status)


def _verify_toc(layout, ready):
    contents = ready.profile.contents
    wanted = [heading for heading in (*layout["front_headings"], *layout["headings"])
              if ((heading["toc"] and contents.first_level <= heading["level"] <= contents.last_level)
                  or (heading["style"] == "ADK References Heading" and ready.profile.references.toc_level))]
    actual = layout["toc_entries"]
    if len(actual) != len(wanted):
        layout["issues"].append({"code": "WORD_TOC_COUNT", "expected": len(wanted), "actual": len(actual)})
    for entry, heading in zip(actual, wanted):
        title = "".join(((heading["number"] or "") + heading["title"]).split())
        if "".join(entry["text"].split()) != title or entry["display_page"] != heading["display_page"]:
            layout["issues"].append({"code": "WORD_TOC_ENTRY", "heading": heading["title"], "page": heading["page"],
                                     "display_page": heading["display_page"], "source": heading.get("source"),
                                     "expected": heading["display_page"], "actual": entry["display_page"]})


def _locate_word_issues(issues, sources):
    for issue in issues:
        anchor = issue.pop("source", None)
        match = re.fullmatch(r"_ADKS(\d+)_(\d+)_[chfpt]", anchor or "")
        if match and int(match[1]) < len(sources):
            issue["path"] = str(sources[int(match[1])])
            issue["line"] = int(match[2])


def _inspect(document, location, ready):
    body = document.element
    stories = [(str(document.part.partname), body)]
    stories.extend(sorted((str(part.partname), part.element) for part in document.part.package.parts
                          if part.content_type in _STORY_TYPES))
    diagnostics = []
    names = Counter()
    fields = Counter()
    sequences = Counter()
    references = []
    anchors = []
    body_bookmarks = ()
    for name, root in stories:
        bookmarks, bookmark_errors = _bookmarks(root)
        if root is body:
            body_bookmarks = bookmarks
        names.update(bookmarks)
        if bookmark_errors:
            diagnostics.append(Diagnostic(location, f"{name} 有 {bookmark_errors} 处无效的书签边界",
                                          "DOCX_BOOKMARK_INVALID"))
        instructions, field_errors = _fields(root)
        if field_errors:
            diagnostics.append(Diagnostic(location, f"{name} 有 {field_errors} 处不完整的 Word 域",
                                          "DOCX_FIELD_INVALID"))
        for kind, target in instructions:
            fields[kind] += 1
            if kind == "SEQ" and target:
                sequences[target] += 1
            elif kind == "REF":
                references.append((name, target))
            elif kind == "PAGEREF":
                anchors.append((name, target))
        anchors.extend((name, link.get(qn("w:anchor"))) for link in root.iter(qn("w:hyperlink"))
                       if link.get(qn("w:anchor")))
    for target, count in sorted(names.items()):
        if count > 1:
            diagnostics.append(Diagnostic(location, f"Word 书签重复：{target}", "DOCX_BOOKMARK_DUPLICATE"))
    for code, links in (("DOCX_REF_UNRESOLVED", references), ("DOCX_LINK_UNRESOLVED", anchors)):
        for name, target in dict.fromkeys(links):
            if names[target.casefold() if target else None] != 1:
                diagnostics.append(Diagnostic(location, f"{name} 无法唯一定位书签：{target or '未指定目标'}", code))

    tables = list(body.iter(qn("w:tbl")))
    code_style_id = document.styles[CODE_TABLE_STYLE].style_id if CODE_TABLE_STYLE in document.styles else None
    table_styles = body.xpath(".//w:tbl/w:tblPr/w:tblStyle/@w:val")
    code_tables = table_styles.count(code_style_id)
    standalone_code = body.xpath('.//w:pStyle[@w:val="ADKCode" and not(ancestor::w:tbl)]')
    evidence = {
        "sections": [_section(section) for section in document.sections],
        "styles": {style.name: _style(style) for style in document.styles
                   if style.type == WD_STYLE_TYPE.PARAGRAPH and (
                       style.name in {"Normal", "Title", "Subtitle", "Footer"} or
                       style.name.startswith(("Heading ", "ADK ")))},
        "fields": dict(sorted(fields.items())),
        "sequences": dict(sorted(sequences.items())),
        "bookmark_count": names.total(),
        "objects": {
            "images": sum(1 for _ in body.iter(qn("pic:pic"))),
            "tables": len(tables) - code_tables,
            "equations": sum(1 for _ in body.iter(qn("m:oMath"))),
            "code_blocks": code_tables + len(standalone_code),
        },
    }
    if ready is not None:
        expected_front = ready.cover is not None or ready.profile.contents.enabled or any(
            block.location.path in ready.manuscript.front_sources for block in ready.manuscript.blocks
        )
        footers = _section_page_fields(document)
        if expected_front and (len(footers) < 2 or any(footers[:-1])):
            diagnostics.append(Diagnostic(location, "封面和目录须位于不显示页码的独立前置节", "DOCX_FRONT_SECTION"))
        if ready.profile.contents.enabled and fields["TOC"] != 1:
            diagnostics.append(Diagnostic(location, "成品须有一个原生目录域", "DOCX_TOC_MISSING"))
        footer = ready.profile.footer
        if footer.page_numbers and (not footers or not footers[-1] or (
            footer.start_page and evidence["sections"][-1].get("start_page") != footer.start_page
        )):
            diagnostics.append(Diagnostic(location, "成品的正文页码域或起始页码与版式不符", "DOCX_BODY_PAGINATION"))
        actual_refs = [target.casefold() for part, target in references
                       if part == str(document.part.partname) and target]
        comparison, issues = _compare_source(ready, location, actual_refs, set(body_bookmarks))
        evidence["source_comparison"] = comparison
        diagnostics.extend(issues)
    return evidence, diagnostics


def _section_page_fields(document):
    # Word may write empty footer parts after updating and saving the document.
    linked = {}
    sections = []
    for section in document.sections:
        for reference in section._sectPr.findall(qn("w:footerReference")):
            part = document.part.related_parts[reference.get(qn("r:id"))]
            instructions, _ = _fields(part.element)
            linked[reference.get(qn("w:type"))] = any(kind == "PAGE" for kind, _ in instructions)
        sections.append(any(linked.values()))
    return sections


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
            issues.append(Diagnostic(
                source_locations[0],
                f"目标 {targets[name]} 的引用域不足，源稿 {len(locations)} 处，成品 {actual[name]} 处",
                "DOCX_SOURCE_REF_MISSING", hint,
            ))
    for name, count in actual.items():
        wanted = len(expected.get(name, ()))
        if count > wanted:
            issues.append(Diagnostic(output, f"目标 {targets.get(name, name)} 的引用域多出 {count - wanted} 处",
                                     "DOCX_SOURCE_REF_EXTRA"))
    if actual == Counter(expected_refs) and actual_refs != expected_refs:
        for index, (wanted, found) in enumerate(zip(expected_refs, actual_refs, strict=True)):
            if wanted != found:
                issues.append(Diagnostic(ready.references[index].location,
                                         f"第 {index + 1} 个正文引用应指向 {targets[wanted]}，成品指向 {targets[found]}",
                                         "DOCX_SOURCE_REF_ORDER"))
                break
    return {
        "input": str(ready.manuscript.path),
        "expected_refs": len(ready.references),
        "actual_refs": actual.total(),
        "expected_bookmarks": len(targets),
        "matched_bookmarks": len(targets.keys() & bookmarks),
    }, issues


def _bookmarks(root):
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
                pending[identifier] = name.casefold()
        elif identifier in pending:
            completed.append(pending.pop(identifier))
        else:
            errors += 1
    return completed, errors + len(pending)


def _instruction(text):
    tokens = [quoted or plain for quoted, plain in _FIELD_TOKENS.findall(text)]
    if not tokens:
        return None
    kind = tokens[0].upper()
    target = tokens[1] if len(tokens) > 1 and not tokens[1].startswith("\\") else None
    return kind, target


def _fields(root):
    marker, code, simple = qn("w:fldChar"), qn("w:instrText"), qn("w:fldSimple")
    instructions = []
    pending = []
    errors = 0
    for element in root.iter(marker, code, simple):
        if element.tag == simple:
            instruction = _instruction(element.get(qn("w:instr"), ""))
            if instruction:
                instructions.append(instruction)
            else:
                errors += 1
        elif element.tag == code:
            if pending and pending[-1] is not None:
                pending[-1].append(element.text or "")
            else:
                errors += 1
        else:
            kind = element.get(qn("w:fldCharType"))
            if kind == "begin":
                pending.append([])
            elif not pending:
                errors += 1
            elif kind == "separate" and pending[-1] is not None:
                instruction = _instruction("".join(pending[-1]))
                pending[-1] = None
                if instruction:
                    instructions.append(instruction)
                else:
                    errors += 1
            elif kind == "end":
                if pending.pop() is not None:
                    errors += 1
            else:
                errors += 1
    return instructions, errors + len(pending)


def _section(section):
    result = {}
    for key, property_name in (("width", "page_width"), ("height", "page_height"), ("top", "top_margin"),
                               ("bottom", "bottom_margin"), ("left", "left_margin"), ("right", "right_margin")):
        value = getattr(section, property_name)
        if value is not None:
            result[f"{key}_cm"] = round(value.cm, 3)
    start = section._sectPr.find(qn("w:pgNumType"))
    if start is not None and (number := start.get(qn("w:start"))) is not None:
        result["start_page"] = int(number)
    return result


def _style(style):
    result = {}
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
    if pf.page_break_before is not None:
        result["page_break_before"] = pf.page_break_before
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
