"""Read static section and style evidence."""

from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.shared import Cm

from agentdocxkit.diagnostics import Diagnostic
from agentdocxkit.inspection.fields import StoryIndex
from agentdocxkit.ooxml.package import section_references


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
        if not body_start and any(ch.has_content for ch in ready.manuscript.body_chapters):
            diagnostics.append(
                Diagnostic(location, "Missing body start bookmark. Rebuild from source.", "DOCX_BODY_START_MISSING")
            )
        if ready.has_front_matter and (body_index < 1 or any(footers[:body_index])):
            diagnostics.append(
                Diagnostic(
                    location,
                    "Cover and TOC require separate front matter without visible page numbers",
                    "DOCX_FRONT_SECTION",
                )
            )
        for i, section in enumerate(document.sections):
            if i >= body_index and not _page_matches(section, ready.profile.page):
                diagnostics.append(
                    Diagnostic(
                        location,
                        f"Body section {i - body_index + 1} paper size, orientation or margins differ from the layout",
                        "DOCX_BODY_PAGE_SETUP",
                    )
                )
            if i > body_index and ready.profile.footer.page_numbers and "start_page" in sections[i]:
                # A trailing empty section can carry copied page settings without numbering any content.
                if any(
                    block._element.xpath(".//w:t|.//w:drawing|.//m:oMath") for block in section.iter_inner_content()
                ):
                    diagnostics.append(
                        Diagnostic(
                            location,
                            f"Unexpected page numbering restart in body section {i - body_index + 1}",
                            "DOCX_BODY_PAGINATION",
                        )
                    )
        footer = ready.profile.footer
        if footer.page_numbers and (
            not 0 <= body_index < len(footers)
            or not all(footers[body_index:])
            or (sections[body_index].get("start_page") != (footer.start_page or None))
        ):
            diagnostics.append(
                Diagnostic(
                    location, "Body page field or starting number differs from the layout", "DOCX_BODY_PAGINATION"
                )
            )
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
                        location,
                        f"Invalid {kind} relationship in section {index}, r:id={rid or 'missing'}",
                        "DOCX_RELATIONSHIP_INVALID",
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
