"""Section and style evidence, pagination and desktop Word checks."""

import re
from pathlib import Path

from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.shared import Cm

from .audit_fields import StoryIndex
from .audit_package import section_references
from .diagnostics import Diagnostic
from .model import Figure, Heading, Table
from .numbered import NUMBERED_BLOCKS
from .project import LayoutChecks
from .results import AuditEvidence
from .style_names import REFERENCES_HEADING
from .validate import ReadyDocument
from .word_layout import LayoutResult, WordIssue, WordLayout, inspect_layout
from .word_xml import SOURCE_PATTERN


def audit_layout(path: Path, ready: ReadyDocument | None, evidence: AuditEvidence, word_timeout: float) -> LayoutResult:
    front = (
        evidence["fields"].get("TOC")
        or any(name.startswith(("ADK Cover ", "ADK Front ")) for name in evidence["styles"])
        or (ready and (ready.manuscript.front_count or ready.resources.cover_docx))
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
        issues = [item.copy() for item in layout["issues"]]
        if ready and ready.resources.cover_docx:
            starts = layout["section_start_pages"]
            if len(starts) != len(evidence["sections"]) or starts[:2] != [1, 2]:
                issue: WordIssue = {"code": "WORD_COVER_PAGES", "path": str(ready.resources.cover_docx.path)}
                if len(starts) != len(evidence["sections"]):
                    issue["expected"], issue["actual"] = len(evidence["sections"]), len(starts)
                elif len(starts) >= 2:
                    issue["expected"], issue["actual"], issue["page"] = 1, starts[1] - 1, starts[1]
                issues.append(issue)
        if ready is not None:
            issues.extend(_verify_heading_numbers(layout, ready))
        if ready is not None and ready.profile.contents.enabled:
            issues.extend(_verify_toc(layout, ready))
        if checks.table_splits and ready:
            expected = sum(
                isinstance(block, Table) for chapter in ready.manuscript.body_chapters for block in chapter.blocks
            )
            if layout["tables_checked"] != expected:
                issues.append({"code": "WORD_TABLE_COUNT", "expected": expected, "actual": layout["tables_checked"]})
        if checks.captions_same_page:
            expected = sum(
                evidence["sequences"].get(NUMBERED_BLOCKS[kind].sequence or "", 0) for kind in (Figure, Table)
            )
            checked = layout["captions_checked"]
            if checked < expected:
                issues.append({"code": "WORD_CAPTION_SOURCE_MISSING", "expected": expected, "actual": checked})
        if ready is not None:
            _locate_word_issues(issues, ready.manuscript.sources)
        result = layout.copy()
        result["issues"] = issues
        if any(issue.get("severity") != "warning" for issue in issues):
            result["status"] = "failed"
        return result
    return layout


def _verify_heading_numbers(layout: WordLayout, ready: ReadyDocument) -> list[WordIssue]:
    issues: list[WordIssue] = []
    expected = [
        block for chapter in ready.manuscript.body_chapters for block in chapter.blocks if isinstance(block, Heading)
    ]
    actual = [h for h in layout["headings"] if h["style"] != REFERENCES_HEADING]
    if len(expected) != len(actual):
        issues.append({"code": "WORD_HEADING_COUNT", "expected": len(expected), "actual": len(actual)})
        return issues
    for block, entry in zip(expected, actual, strict=True):
        numbered = ready.profile.headings.numbering != "none" and block.number
        if numbered != bool((entry["number"] or "").strip()):
            issues.append(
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
    return issues


def _verify_toc(layout: WordLayout, ready: ReadyDocument) -> list[WordIssue]:
    issues: list[WordIssue] = []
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
        issues.append({"code": "WORD_TOC_COUNT", "expected": len(wanted), "actual": len(actual)})
    for entry, heading in zip(actual, wanted, strict=False):
        title = "".join(((heading["number"] or "") + heading["title"]).split())
        if "".join(entry["text"].split()) != title or entry["display_page"] != heading["display_page"]:
            issues.append(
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
    return issues


def _locate_word_issues(issues: list[WordIssue], sources: tuple[Path, ...]) -> None:
    for issue in issues:
        anchor = issue.pop("source", None)
        match = re.fullmatch(SOURCE_PATTERN, anchor or "")
        if match and int(match[1]) < len(sources):
            issue["path"] = str(sources[int(match[1])])
            issue["line"] = int(match[2])


def inspect_sections(document, location, ready, story: StoryIndex):
    body_start = story.body_start
    sections = [_section(section) for section in document.sections]
    body_index = (
        sum(
            # A paragraph's sectPr precedes its runs but takes effect at the paragraph end.
            max(story.positions[n] for n in para.iter()) < body_start.start
            for para in document.element.body.xpath("./w:p[w:pPr/w:sectPr]")
        )
        if body_start
        else len(document.sections) - 1
    )
    footers, diagnostics = _section_page_fields(document, story.page_parts, location, body_index)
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
        for i, section in enumerate(document.sections):
            if i >= body_index and not _page_matches(section, ready.profile.page):
                diagnostics.append(
                    Diagnostic(
                        location,
                        f"正文第 {i - body_index + 1} 节的纸张、方向或页边距与版式不符",
                        "DOCX_BODY_PAGE_SETUP",
                    )
                )
            if i > body_index and ready.profile.footer.page_numbers and "start_page" in sections[i]:
                # A trailing empty section can carry copied page settings without numbering any content.
                if any(
                    block._element.xpath(".//w:t|.//w:drawing|.//m:oMath") for block in section.iter_inner_content()
                ):
                    diagnostics.append(
                        Diagnostic(location, f"正文第 {i - body_index + 1} 节意外重启页码", "DOCX_BODY_PAGINATION")
                    )
        footer = ready.profile.footer
        if footer.page_numbers and (
            not 0 <= body_index < len(footers)
            or not all(footers[body_index:])
            or (sections[body_index].get("start_page") != (footer.start_page or None))
        ):
            diagnostics.append(Diagnostic(location, "成品的正文页码域或起始页码与版式不符", "DOCX_BODY_PAGINATION"))
    return sections, diagnostics


def _section_page_fields(document, page_parts, location, front_count=0):
    # Only omitted references inherit a preceding footer of the same type.
    linked = {}
    sections = []
    issues = []
    for index, section in enumerate(document.sections, 1):
        for kind, variant, rid, target in section_references(document, section._sectPr):
            if target is None:
                issues.append(
                    Diagnostic(
                        location, f"第 {index} 节 {kind} 关系无效，r:id={rid or '缺失'}", "DOCX_RELATIONSHIP_INVALID"
                    )
                )
            if kind == "footerReference":
                linked[variant] = target is not None and str(target.partname) in page_parts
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


_PAGE_PROPERTIES = (
    ("width", "page_width"),
    ("height", "page_height"),
    ("top", "top_margin"),
    ("bottom", "bottom_margin"),
    ("left", "left_margin"),
    ("right", "right_margin"),
)


def _page_matches(section, layout):
    expected = WD_ORIENT.LANDSCAPE if layout.width_cm > layout.height_cm else WD_ORIENT.PORTRAIT
    if section.orientation != expected:
        return False
    for dimension, attr in _PAGE_PROPERTIES:
        actual = getattr(section, attr)
        wanted = Cm(getattr(layout, dimension + "_cm"))
        if actual is None or abs(actual.twips - wanted.twips) > 1:
            return False
    return True


def _section(section):
    result = {}
    for key, property_name in _PAGE_PROPERTIES:
        value = getattr(section, property_name)
        if value is not None:
            result[f"{key}_cm"] = round(value.cm, 3)
    start = section._sectPr.find(qn("w:pgNumType"))
    if start is not None and (number := start.get(qn("w:start"))) is not None:
        result["start_page"] = int(number)
    return result


def style_evidence(style):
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
